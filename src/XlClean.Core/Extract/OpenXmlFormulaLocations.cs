namespace XlClean.Core.Extract;

using System.IO.Packaging;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using XlClean.Core.Styles;

/// <summary>Whether a tainted location fails the file or only warns.</summary>
internal enum FormulaLocationKind
{
    /// <summary>A formula outside the cells that extraction cannot freeze; tainted fails the file.</summary>
    Content,

    /// <summary>A hyperlink target; tainted only warns, because it is navigation, not data.</summary>
    Hyperlink,
}

/// <summary>A formula-bearing location outside the worksheet cells and table definitions.</summary>
/// <param name="Description">What the location is, for the failure message.</param>
/// <param name="Sheet">The kept sheet the location belongs to, which its local names resolve against.</param>
/// <param name="Text">The formula text as stored, for the failure message.</param>
internal sealed record FormulaLocation(
    FormulaLocationKind Kind,
    string Description,
    int Sheet,
    string Text,
    FormulaReferences References);

/// <summary>What the scan of the parts reachable from kept worksheets found.</summary>
/// <param name="UsedPivotCaches">Pivot cache definition parts that a kept pivot table uses.</param>
internal sealed record FormulaLocationScan(IReadOnlyList<FormulaLocation> Locations, IReadOnlySet<Uri> UsedPivotCaches);

/// <summary>
/// Walks every XML part reachable from kept worksheets over an explicit list of formula-bearing
/// elements and attributes, outside cell formulas and table formula definitions.
/// </summary>
/// <remarks>
/// <para>
/// Read: in worksheets, conditional-format and data-validation formulas (including the x14
/// extension form), color-scale and data-bar thresholds, sparkline ranges, form-control links,
/// linked-object links, data-consolidation references, and hyperlink locations; in drawings and
/// chart drawings, shape text links, linked-picture (camera) ranges, and internal hyperlinks; in
/// charts, series and label formulas, data-label ranges, and pivot-chart sources; in chartEx,
/// data formulas; in control properties and legacy VML, form-control links and linked-picture
/// formulas; for kept pivot tables, the cache source. A hyperlink location counts only when the
/// hyperlink has no external target: with one, the location is a place in that target.
/// </para>
/// <para>
/// Pivot cache calculated fields and items name fields, not cells, so they are not read.
/// Table formula definitions are cell-like and handled by the transform.
/// </para>
/// </remarks>
internal static class OpenXmlFormulaLocations
{
    private const string WorksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    private const string DrawingContentType = "application/vnd.openxmlformats-officedocument.drawing+xml";
    private const string ChartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    private const string ChartShapesContentType = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml";
    private const string ChartExContentType = "application/vnd.ms-office.chartex+xml";
    private const string ControlPropertiesContentType = "application/vnd.ms-excel.controlproperties+xml";
    private const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
    private const string PivotTableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";

    private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string ExcelMainNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string Chart2012Namespace = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private const string ChartExNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    private const string VmlExcelNamespace = "urn:schemas-microsoft-com:office:excel";
    private const string Drawing2010Namespace = "http://schemas.microsoft.com/office/drawing/2010/main";

    private static readonly string[] ControlFormulaAttributes = ["fmlaLink", "fmlaRange", "fmlaTxbx", "fmlaGroup"];

    private static readonly HashSet<string> VmlFormulaElements = new(StringComparer.Ordinal)
    {
        "FmlaLink",
        "FmlaRange",
        "FmlaTxbx",
        "FmlaGroup",
        "FmlaPict",
    };

    public static FormulaLocationScan Scan(
        Package package,
        OpenXmlExtractWorkbook workbook,
        ExtractTaintModel model,
        IEnumerable<int> keptSheets,
        CancellationToken cancellationToken) =>
        Scan(package, keptSheets.Select(sheet => (sheet, workbook.Sheets[sheet].Part!)), model, cancellationToken);

    /// <summary>
    /// Scans the XML parts reachable from each kept worksheet part. The .xlsb transform uses this
    /// for its drawings, charts, and controls; binary parts are not read here.
    /// </summary>
    public static FormulaLocationScan Scan(
        Package package,
        IEnumerable<(int Sheet, PackagePart Part)> keptWorksheets,
        ExtractTaintModel model,
        CancellationToken cancellationToken)
    {
        List<FormulaLocation> locations = [];
        HashSet<Uri> usedPivotCaches = [];
        HashSet<Uri> visited = [];

        foreach ((int sheet, PackagePart worksheet) in keptWorksheets)
        {
            Queue<PackagePart> pending = new([worksheet]);
            while (pending.Count > 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                PackagePart part = pending.Dequeue();
                if (!visited.Add(part.Uri))
                {
                    continue;
                }

                ScanPart(part, sheet, model, locations, usedPivotCaches, cancellationToken);
                foreach (PackageRelationship relationship in part.GetRelationships())
                {
                    if (relationship.TargetMode != TargetMode.Internal)
                    {
                        continue;
                    }

                    Uri target = PackUriHelper.ResolvePartUri(part.Uri, relationship.TargetUri);
                    if (package.PartExists(target))
                    {
                        pending.Enqueue(package.GetPart(target));
                    }
                }
            }
        }

        return new FormulaLocationScan(locations.AsReadOnly(), usedPivotCaches);
    }

    private static void ScanPart(
        PackagePart part,
        int sheet,
        ExtractTaintModel model,
        List<FormulaLocation> locations,
        HashSet<Uri> usedPivotCaches,
        CancellationToken cancellationToken)
    {
        void Add(FormulaLocationKind kind, string description, string text) =>
            locations.Add(new FormulaLocation(kind, description, sheet, text, OpenXmlFormulaScanner.Scan(text)));

        switch (part.ContentType)
        {
            case WorksheetContentType:
                ScanWorksheet(part, Add, (description, text, references) =>
                    locations.Add(new FormulaLocation(FormulaLocationKind.Content, description, sheet, text, references)), cancellationToken);
                break;

            case DrawingContentType or ChartShapesContentType:
                foreach (XElement element in Load(part).Descendants())
                {
                    if ((string?)element.Attribute("textlink") is { Length: > 0 } link)
                    {
                        Add(FormulaLocationKind.Content, "shape text link", link);
                    }

                    if (element.Name == XName.Get("cameraTool", Drawing2010Namespace) &&
                        (string?)element.Attribute("cellRange") is { Length: > 0 } range)
                    {
                        Add(FormulaLocationKind.Content, "linked picture", range);
                    }
                }

                ScanHyperlinkRelationships(part, text => Add(FormulaLocationKind.Hyperlink, "hyperlink", text));
                break;

            case ChartContentType:
                foreach (XElement element in Load(part).Descendants())
                {
                    if (element.Name == XName.Get("f", ChartNamespace) ||
                        element.Name == XName.Get("f", Chart2012Namespace) ||
                        element.Name == XName.Get("sqref", Chart2012Namespace))
                    {
                        Add(FormulaLocationKind.Content, "chart", element.Value);
                    }
                    else if (element.Name == XName.Get("name", ChartNamespace) &&
                        element.Parent?.Name == XName.Get("pivotSource", ChartNamespace))
                    {
                        locations.Add(new FormulaLocation(FormulaLocationKind.Content, "pivot chart", sheet, element.Value, PivotChartSource(element.Value)));
                    }
                }

                break;

            case ChartExContentType:
                foreach (XElement element in Load(part).Descendants(XName.Get("f", ChartExNamespace)))
                {
                    Add(FormulaLocationKind.Content, "chart", element.Value);
                }

                break;

            case ControlPropertiesContentType:
                foreach (XElement element in Load(part).DescendantsAndSelf())
                {
                    foreach (string attribute in ControlFormulaAttributes)
                    {
                        if ((string?)element.Attribute(attribute) is { Length: > 0 } formula)
                        {
                            Add(FormulaLocationKind.Content, "form control", formula);
                        }
                    }
                }

                break;

            case VmlContentType:
                ScanVml(part, (element, text) => Add(
                    FormulaLocationKind.Content,
                    element == "FmlaPict" ? "linked picture" : "form control",
                    text));
                break;

            case PivotTableContentType:
                (string text, FormulaReferences references) = PivotSource(part, model, usedPivotCaches);
                locations.Add(new FormulaLocation(FormulaLocationKind.Content, "pivot table", sheet, text, references));
                break;
        }
    }

    private static void ScanWorksheet(
        PackagePart part,
        Action<FormulaLocationKind, string, string> add,
        Action<string, string, FormulaReferences> addReferences,
        CancellationToken cancellationToken)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        List<string> ancestors = [];
        long elements = 0;
        reader.MoveToContent();
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.EndElement)
            {
                ancestors.RemoveAt(ancestors.Count - 1);
                reader.Read();
                continue;
            }

            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }

            if (++elements % 4096 == 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
            }

            string namespaceName = reader.NamespaceURI;
            string localName = reader.LocalName;

            // Cell formulas are the transform's.
            if (namespaceName == MainNamespace && localName == "sheetData")
            {
                reader.Skip();
                continue;
            }

            if (namespaceName == MainNamespace)
            {
                switch (localName)
                {
                    case "cfvo" when reader.GetAttribute("val") is { Length: > 0 } threshold:
                        add(FormulaLocationKind.Content, "conditional format", threshold);
                        break;
                    case "controlPr":
                        foreach (string attribute in new[] { "linkedCell", "listFillRange" })
                        {
                            if (reader.GetAttribute(attribute) is { Length: > 0 } link)
                            {
                                add(FormulaLocationKind.Content, "form control", link);
                            }
                        }

                        break;
                    case "oleObject" when reader.GetAttribute("link") is { Length: > 0 } link:
                        add(FormulaLocationKind.Content, "linked object", link);
                        break;
                    case "hyperlink" when reader.GetAttribute("location") is { Length: > 0 } location &&
                        !HasExternalTarget(part, reader.GetAttribute("id", OpenXmlExtractWorkbook.RelationshipNamespace)):
                        add(FormulaLocationKind.Hyperlink, "hyperlink", location);
                        break;
                    case "dataRef":
                        addReferences(
                            "data consolidation reference",
                            reader.GetAttribute("sheet") ?? reader.GetAttribute("name") ?? string.Empty,
                            DataConsolidationReference(reader));
                        break;
                }
            }

            bool formulaText =
                (namespaceName == MainNamespace && localName is "formula" or "formula1" or "formula2") ||
                (namespaceName == ExcelMainNamespace && localName == "f");
            if (formulaText)
            {
                string description = DescribeFormula(ancestors);
                add(FormulaLocationKind.Content, description, reader.ReadElementContentAsString());
                continue;
            }

            if (reader.IsEmptyElement)
            {
                reader.Read();
            }
            else
            {
                ancestors.Add(localName);
                reader.Read();
            }
        }
    }

    /// <summary>
    /// Whether a relationship id names an external target of <paramref name="part"/>, as a
    /// hyperlink to another file or a web page does.
    /// </summary>
    internal static bool HasExternalTarget(PackagePart part, string? relationshipId) =>
        relationshipId is { Length: > 0 } &&
        part.RelationshipExists(relationshipId) &&
        part.GetRelationship(relationshipId).TargetMode == TargetMode.External;

    /// <summary>
    /// Whether a pivot cache's source is a worksheet range, table, or defined name of this
    /// workbook, so that, unused, it can be deleted. Caches of external data, OLAP cubes (which
    /// cube functions may use without a pivot table), consolidations, and scenarios are kept.
    /// </summary>
    internal static bool HasWorkbookSource(PackagePart cache)
    {
        XElement? source = CacheSource(cache);
        if (source is null || (string?)source.Attribute("type") != "worksheet")
        {
            return false;
        }

        XElement[] ranges = [.. source.Elements(XName.Get("worksheetSource", MainNamespace))];
        return ranges.Length == 1 &&
            ranges[0].Attribute(OpenXmlExtractWorkbook.Relationships + "id") is null &&
            (ranges[0].Attribute("sheet") is not null || ranges[0].Attribute("name") is not null);
    }

    private static string DescribeFormula(List<string> ancestors)
    {
        for (int index = ancestors.Count - 1; index >= 0; index--)
        {
            switch (ancestors[index])
            {
                case "sparklineGroup" or "sparkline":
                    return "sparkline";
                case "dataValidation":
                    return "data validation";
                case "cfRule" or "conditionalFormatting":
                    return "conditional format";
            }
        }

        return "formula";
    }

    private static FormulaReferences DataConsolidationReference(XmlReader reader)
    {
        FormulaReferences.Builder references = new();
        if (reader.GetAttribute("id", OpenXmlExtractWorkbook.RelationshipNamespace) is not null)
        {
            references.MarkExternal();
            return references.Build();
        }

        if (reader.GetAttribute("sheet") is { } sheet)
        {
            references.AddSheet(new SheetSpan(sheet, null));
            return references.Build();
        }

        if (reader.GetAttribute("name") is { } name)
        {
            references.AddName(new NameReference(null, name));
            return references.Build();
        }

        return FormulaReferences.Unreadable;
    }

    private static void ScanHyperlinkRelationships(PackagePart part, Action<string> add)
    {
        foreach (PackageRelationship relationship in part.GetRelationshipsByType(OpenXmlExtractWorkbook.HyperlinkRelationship))
        {
            string target = relationship.TargetUri.OriginalString;
            if (target.StartsWith('#'))
            {
                add(Uri.UnescapeDataString(target[1..]));
            }
        }
    }

    // A pivot chart names its pivot table as "[Book.xlsx]Sheet!PivotTable", with the sheet
    // quoted when it needs to be. A pivot chart can only show a pivot table of its own workbook,
    // so a named book is this one, under the file name it was saved with; an index other than
    // [0] is an external link. The part after the last '!' is a pivot table name, not a reference.
    private static FormulaReferences PivotChartSource(string value)
    {
        int bang = value.LastIndexOf('!');
        if (bang <= 0)
        {
            return FormulaReferences.Unreadable;
        }

        string sheet = value[..bang];
        FormulaReferences.Builder references = new();
        if (sheet.StartsWith('['))
        {
            int bracket = sheet.IndexOf(']', StringComparison.Ordinal);
            if (bracket < 0)
            {
                return FormulaReferences.Unreadable;
            }

            string book = sheet[1..bracket];
            if (book.Length > 0 && book.All(char.IsAsciiDigit) && book.Any(digit => digit != '0'))
            {
                references.MarkExternal();
                return references.Build();
            }

            sheet = sheet[(bracket + 1)..];
        }

        if (sheet.Length >= 2 && sheet[0] == '\'' && sheet[^1] == '\'')
        {
            sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
        }

        if (sheet.Length == 0)
        {
            return FormulaReferences.Unreadable;
        }

        references.AddSheet(new SheetSpan(sheet, null));
        return references.Build();
    }

    // Reports each formula element's local name and text.
    private static void ScanVml(PackagePart part, Action<string, string> add)
    {
        try
        {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
            reader.Read();
            while (!reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.Element &&
                    reader.NamespaceURI == VmlExcelNamespace &&
                    VmlFormulaElements.Contains(reader.LocalName))
                {
                    // Reading the content leaves the reader on the node after the element, which
                    // may be the next formula element, so it is not read past.
                    string element = reader.LocalName;
                    add(element, reader.ReadElementContentAsString());
                    continue;
                }

                reader.Read();
            }
        }
        catch (XmlException)
        {
            // Legacy VML is not always well-formed XML. Without a readable form-control link it
            // holds nothing to check; with one, its references cannot be proven.
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using StreamReader text = new(stream, Encoding.UTF8);
            string content = text.ReadToEnd();
            foreach (string element in VmlFormulaElements)
            {
                if (content.Contains(element, StringComparison.OrdinalIgnoreCase))
                {
                    throw ExtractFailureException.Unsupported(
                        $"The legacy drawing '{part.Uri}' has form-control or linked-picture formulas in markup this tool cannot read.");
                }
            }
        }
    }

    private static (string Text, FormulaReferences References) PivotSource(
        PackagePart pivotTable,
        ExtractTaintModel model,
        HashSet<Uri> usedPivotCaches)
    {
        PackagePart? cache = OpenXmlStyleReader
            .GetRelatedParts(pivotTable, OpenXmlExtractWorkbook.PivotCacheDefinitionRelationship)
            .SingleOrDefault();
        if (cache is null)
        {
            return ("no pivot cache", FormulaReferences.Unreadable);
        }

        usedPivotCaches.Add(cache.Uri);
        XNamespace main = MainNamespace;
        XElement? source = CacheSource(cache);
        string type = (string?)source?.Attribute("type") ?? string.Empty;
        if (type == "external")
        {
            // A connection, not a workbook range.
            return ("external data connection", FormulaReferences.None);
        }

        IEnumerable<XElement> ranges = type switch
        {
            "worksheet" => source?.Elements(main + "worksheetSource") ?? [],
            "consolidation" => source?.Descendants(main + "rangeSet") ?? [],
            _ => [],
        };

        FormulaReferences.Builder references = new();
        List<string> described = [];
        bool any = false;
        foreach (XElement range in ranges)
        {
            any = true;
            if (range.Attribute(OpenXmlExtractWorkbook.Relationships + "id") is not null)
            {
                references.MarkExternal();
                described.Add("another workbook");
            }
            else if ((string?)range.Attribute("sheet") is { } sheet)
            {
                references.AddSheet(new SheetSpan(sheet, null));
                described.Add($"{sheet}!{(string?)range.Attribute("ref")}");
            }
            else if ((string?)range.Attribute("name") is { } name && model.HasNameOrTable(name))
            {
                references.AddName(new NameReference(null, name));
                described.Add(name);
            }
            else
            {
                return ((string?)range.Attribute("name") ?? type, FormulaReferences.Unreadable);
            }
        }

        return any
            ? (string.Join(", ", described), references.Build())
            : ($"cache source '{type}'", FormulaReferences.Unreadable);
    }

    // Streams to the cache source, so cached items and fields of a large cache are not loaded.
    private static XElement? CacheSource(PackagePart cache)
    {
        using Stream stream = cache.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        reader.MoveToContent();
        if (!reader.Read())
        {
            return null;
        }

        while (reader.Depth == 1)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == MainNamespace && reader.LocalName == "cacheSource")
            {
                return (XElement)XNode.ReadFrom(reader);
            }

            if (reader.NodeType == XmlNodeType.Element)
            {
                reader.Skip();
            }
            else if (!reader.Read())
            {
                break;
            }
        }

        return null;
    }

    private static XElement Load(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        return XDocument.Load(reader).Root ?? throw new InvalidDataException($"Part '{part.Uri}' has no root element.");
    }
}
