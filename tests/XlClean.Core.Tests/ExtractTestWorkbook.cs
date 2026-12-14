namespace XlClean.Core.Tests;

using System.IO.Packaging;
using System.Text;

/// <summary>
/// Builds multi-sheet .xlsx packages from raw part XML for extraction tests, so each test states
/// exactly the formulas, names, and parts it is about.
/// </summary>
internal sealed class ExtractTestWorkbook
{
    public const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    public const string Xm = "http://schemas.microsoft.com/office/excel/2006/main";
    public const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public const string SharedStringsUri = "/xl/sharedStrings.xml";
    public const string WorkbookUri = "/xl/workbook.xml";
    public const string AppUri = "/docProps/app.xml";
    public const string CalcChainUri = "/xl/calcChain.xml";
    public const string ExternalLinkUri = "/xl/externalLinks/externalLink1.xml";
    public const string VbaProjectUri = "/xl/vbaProject.bin";
    public const string PivotTableRelationship = RelationshipNamespace + "/pivotTable";
    public const string PivotCacheRelationship = RelationshipNamespace + "/pivotCacheDefinition";
    public const string PivotRecordsRelationship = RelationshipNamespace + "/pivotCacheRecords";
    public const string PivotTableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
    public const string PivotCacheContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
    public const string PivotRecordsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";

    /// <summary>The project and the signatures <see cref="AddSignatures"/> relates to it.</summary>
    public static readonly string[] ProjectParts = [VbaProjectUri, "/xl/vbaProjectSignature.bin", "/xl/vbaProjectSignatureAgile.bin"];

    private readonly List<SheetSpec> sheets = [];
    private readonly List<string> strings = [];
    private readonly List<(string Sheet, string Xml)> tables = [];
    private readonly List<PartSpec> sheetParts = [];
    private readonly List<PartSpec> workbookParts = [];
    private string definedNames = string.Empty;
    private string beforeSheets = string.Empty;
    private string afterDefinedNames = string.Empty;
    private bool externalLink;
    private bool macros;
    private bool appProperties;
    private bool calcChain;

    public static string WorksheetUri(int index) => $"/xl/worksheets/sheet{index + 1}.xml";

    /// <param name="name">The sheet name.</param>
    /// <param name="sheetData">The content of sheetData.</param>
    /// <param name="after">Worksheet content after sheetData, before tableParts.</param>
    /// <param name="state">The sheet's visibility, or null for visible.</param>
    /// <param name="before">Worksheet content before sheetData, such as dimension or sheetViews.</param>
    public ExtractTestWorkbook Sheet(string name, string sheetData, string after = "", string? state = null, string before = "")
    {
        sheets.Add(new SheetSpec(name, sheetData, after, state, Chart: false, before));
        return this;
    }

    public ExtractTestWorkbook ChartSheet(string name)
    {
        sheets.Add(new SheetSpec(name, string.Empty, string.Empty, null, Chart: true, string.Empty));
        return this;
    }

    public ExtractTestWorkbook Strings(params string[] values)
    {
        strings.AddRange(values);
        return this;
    }

    public ExtractTestWorkbook Names(string xml)
    {
        definedNames = xml;
        return this;
    }

    public ExtractTestWorkbook WorkbookXml(string before = "", string afterNames = "")
    {
        beforeSheets = before;
        afterDefinedNames = afterNames;
        return this;
    }

    public ExtractTestWorkbook Table(string sheet, string xml)
    {
        tables.Add((sheet, xml));
        return this;
    }

    /// <summary>Adds a part related from a sheet, and optionally a part related from that part.</summary>
    public ExtractTestWorkbook SheetPart(
        string sheet,
        string relationshipType,
        string contentType,
        string uri,
        string xml,
        string relationshipId,
        PartSpec? child = null)
    {
        sheetParts.Add(new PartSpec(sheet, relationshipType, contentType, uri, xml, relationshipId, child));
        return this;
    }

    public ExtractTestWorkbook WorkbookPart(string relationshipType, string contentType, string uri, string xml, string relationshipId)
    {
        workbookParts.Add(new PartSpec(null, relationshipType, contentType, uri, xml, relationshipId, null));
        return this;
    }

    public ExtractTestWorkbook ExternalLink()
    {
        externalLink = true;
        return this;
    }

    public ExtractTestWorkbook Macros()
    {
        macros = true;
        return this;
    }

    public ExtractTestWorkbook AppProperties()
    {
        appProperties = true;
        return this;
    }

    public ExtractTestWorkbook CalcChain()
    {
        calcChain = true;
        return this;
    }

    public void Save(string path)
    {
        using Package package = Package.Open(path, FileMode.CreateNew, FileAccess.ReadWrite);
        string sheetEntries = string.Concat(sheets.Select((sheet, index) =>
            $"""<sheet name="{Escape(sheet.Name)}" sheetId="{index + 1}"{(sheet.State is null ? string.Empty : $" state=\"{sheet.State}\"")} r:id="rIdSheet{index + 1}"/>"""));
        string names = definedNames.Length == 0 ? string.Empty : $"<definedNames>{definedNames}</definedNames>";
        string externalReferences = externalLink ? """<externalReferences><externalReference r:id="rIdLink1"/></externalReferences>""" : string.Empty;
        PackagePart workbook = AddPart(
            package,
            WorkbookUri,
            macros
                ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
                : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{"\r\n"}<workbook xmlns="{Main}" xmlns:r="{RelationshipNamespace}">{beforeSheets}<sheets>{sheetEntries}</sheets>{externalReferences}{names}{afterDefinedNames}</workbook>""");
        package.CreateRelationship(workbook.Uri, TargetMode.Internal, $"{RelationshipNamespace}/officeDocument", "rId1");

        for (int index = 0; index < sheets.Count; index++)
        {
            SheetSpec sheet = sheets[index];
            if (sheet.Chart)
            {
                PackagePart chartSheet = AddPart(
                    package,
                    $"/xl/chartsheets/sheet{index + 1}.xml",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml",
                    $"""<chartsheet xmlns="{Main}"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>""");
                workbook.CreateRelationship(chartSheet.Uri, TargetMode.Internal, $"{RelationshipNamespace}/chartsheet", $"rIdSheet{index + 1}");
                continue;
            }

            string[] sheetTables = [.. tables.Where(table => table.Sheet == sheet.Name).Select(table => table.Xml)];
            string tableParts = sheetTables.Length == 0
                ? string.Empty
                : $"""<tableParts count="{sheetTables.Length}">{string.Concat(sheetTables.Select((_, tableIndex) => $"""<tablePart r:id="rIdTable{tableIndex + 1}"/>"""))}</tableParts>""";
            PackagePart worksheet = AddPart(
                package,
                WorksheetUri(index),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>{"\r\n"}<worksheet xmlns="{Main}" xmlns:r="{RelationshipNamespace}" xmlns:mc="{Mc}" xmlns:x14="{X14}" xmlns:xm="{Xm}">{sheet.Before}<sheetData>{sheet.SheetData}</sheetData>{sheet.After}{tableParts}</worksheet>""");
            workbook.CreateRelationship(worksheet.Uri, TargetMode.Internal, $"{RelationshipNamespace}/worksheet", $"rIdSheet{index + 1}");

            for (int tableIndex = 0; tableIndex < sheetTables.Length; tableIndex++)
            {
                string tableUri = $"/xl/tables/table{index + 1}_{tableIndex + 1}.xml";
                AddPart(package, tableUri, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml", sheetTables[tableIndex]);
                worksheet.CreateRelationship(new Uri(tableUri, UriKind.Relative), TargetMode.Internal, $"{RelationshipNamespace}/table", $"rIdTable{tableIndex + 1}");
            }

            foreach (PartSpec spec in sheetParts.Where(spec => spec.Sheet == sheet.Name))
            {
                AddRelatedPart(package, worksheet, spec);
            }
        }

        if (strings.Count > 0)
        {
            PackagePart sharedStrings = AddPart(
                package,
                SharedStringsUri,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
                $"""<sst xmlns="{Main}" count="{strings.Count}" uniqueCount="{strings.Count}">{string.Concat(strings.Select(value => $"<si><t>{Escape(value)}</t></si>"))}</sst>""");
            workbook.CreateRelationship(sharedStrings.Uri, TargetMode.Internal, $"{RelationshipNamespace}/sharedStrings", "rIdStrings");
        }

        PackagePart styles = AddPart(
            package,
            "/xl/styles.xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
            $"""<styleSheet xmlns="{Main}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>""");
        workbook.CreateRelationship(styles.Uri, TargetMode.Internal, $"{RelationshipNamespace}/styles", "rIdStyles");

        if (externalLink)
        {
            PackagePart link = AddPart(
                package,
                ExternalLinkUri,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml",
                $"""<externalLink xmlns="{Main}" xmlns:r="{RelationshipNamespace}"><externalBook r:id="rId1"><sheetNames><sheetName val="Other"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>7</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>""");
            link.CreateRelationship(new Uri("file:///C:/Other.xlsx", UriKind.Absolute), TargetMode.External, $"{RelationshipNamespace}/externalLinkPath", "rId1");
            workbook.CreateRelationship(link.Uri, TargetMode.Internal, $"{RelationshipNamespace}/externalLink", "rIdLink1");
        }

        if (macros)
        {
            PackagePart project = package.CreatePart(new Uri(VbaProjectUri, UriKind.Relative), "application/vnd.ms-office.vbaProject");
            using (Stream stream = project.GetStream(FileMode.Create, FileAccess.Write))
            {
                stream.Write("macro payload"u8);
            }

            workbook.CreateRelationship(project.Uri, TargetMode.Internal, "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "rIdVba");
        }

        if (calcChain)
        {
            PackagePart chain = AddPart(
                package,
                CalcChainUri,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
                $"""<calcChain xmlns="{Main}"><c r="A1" i="1"/></calcChain>""");
            workbook.CreateRelationship(chain.Uri, TargetMode.Internal, $"{RelationshipNamespace}/calcChain", "rIdChain");
        }

        foreach (PartSpec spec in workbookParts)
        {
            AddRelatedPart(package, workbook, spec);
        }

        if (appProperties)
        {
            string titles = string.Concat(sheets.Select(sheet => $"<vt:lpstr>{Escape(sheet.Name)}</vt:lpstr>"));
            PackagePart app = AddPart(
                package,
                AppUri,
                "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                $"""<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>{sheets.Count}</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="{sheets.Count}" baseType="lpstr">{titles}</vt:vector></TitlesOfParts></Properties>""");
            package.CreateRelationship(app.Uri, TargetMode.Internal, $"{RelationshipNamespace}/extended-properties", "rId2");
        }
    }

    public static string ReadPart(string path, string uri)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        using Stream stream = package.GetPart(new Uri(uri, UriKind.Relative)).GetStream(FileMode.Open, FileAccess.Read);
        using StreamReader reader = new(stream, Encoding.UTF8);
        return reader.ReadToEnd();
    }

    public static bool PartExists(string path, string uri)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return package.PartExists(new Uri(uri, UriKind.Relative));
    }

    public static string[] PartUris(string path)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return [.. package.GetParts().Select(part => part.Uri.OriginalString)];
    }

    /// <summary>Every part's text, relationship parts included, for searching a whole package.</summary>
    public static string AllText(string path)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        StringBuilder text = new();
        foreach (PackagePart part in package.GetParts())
        {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using StreamReader reader = new(stream, Encoding.UTF8);
            text.Append(reader.ReadToEnd());
        }

        return text.ToString();
    }

    public static void ReplacePart(string path, string uri, string xml)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite);
        PackagePart part = package.GetPart(new Uri(uri, UriKind.Relative));
        using Stream stream = part.GetStream(FileMode.Create, FileAccess.Write);
        stream.Write(Encoding.UTF8.GetBytes(xml));
    }

    public static string PivotTable(string name, int cacheId) =>
        $"""<pivotTableDefinition xmlns="{Main}" name="{name}" cacheId="{cacheId}" dataCaption="Values"><location ref="C1:D3" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"/></pivotTableDefinition>""";

    public static string PivotCache(string sheet) =>
        $"""<pivotCacheDefinition xmlns="{Main}" xmlns:r="{RelationshipNamespace}" r:id="rId1"><cacheSource type="worksheet"><worksheetSource ref="A1:A2" sheet="{sheet}"/></cacheSource><cacheFields count="1"><cacheField name="A"/></cacheFields></pivotCacheDefinition>""";

    /// <summary>
    /// Relates /xl/pivotTables/pivotTableN.xml to /xl/pivotCache/pivotCacheDefinitionN.xml, and
    /// each cache to records, as Excel does, for N of 1 and 2.
    /// </summary>
    public static void LinkPivotTables(string path)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite);
        for (int index = 1; index <= 2; index++)
        {
            Uri cache = new($"/xl/pivotCache/pivotCacheDefinition{index}.xml", UriKind.Relative);
            if (!package.PartExists(cache))
            {
                continue;
            }

            Uri records = new($"/xl/pivotCache/pivotCacheRecords{index}.xml", UriKind.Relative);
            PackagePart recordsPart = package.CreatePart(records, PivotRecordsContentType);
            using (Stream stream = recordsPart.GetStream(FileMode.Create, FileAccess.Write))
            {
                stream.Write(Encoding.UTF8.GetBytes($"""<pivotCacheRecords xmlns="{Main}" count="0"/>"""));
            }

            package.GetPart(cache).CreateRelationship(records, TargetMode.Internal, PivotRecordsRelationship, "rId1");
            Uri table = new($"/xl/pivotTables/pivotTable{index}.xml", UriKind.Relative);
            if (package.PartExists(table))
            {
                package.GetPart(table).CreateRelationship(cache, TargetMode.Internal, PivotCacheRelationship, "rId1");
            }
        }
    }

    /// <summary>Adds a part related from the package root, such as a thumbnail.</summary>
    public static void AddPackagePart(string path, string uri, string contentType, string relationshipType, byte[] content)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite);
        PackagePart part = package.CreatePart(new Uri(uri, UriKind.Relative), contentType);
        using (Stream stream = part.GetStream(FileMode.Create, FileAccess.Write))
        {
            stream.Write(content);
        }

        package.CreateRelationship(part.Uri, TargetMode.Internal, relationshipType);
    }

    /// <summary>
    /// Relates two signature parts to the VBA project, as Excel does for a signed project; only
    /// the project reaches them.
    /// </summary>
    public static void AddSignatures(string path)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite);
        PackagePart project = package.GetPart(new Uri(VbaProjectUri, UriKind.Relative));
        foreach ((string name, string type) in new[]
        {
            ("vbaProjectSignature", "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature"),
            ("vbaProjectSignatureAgile", "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile"),
        })
        {
            PackagePart signature = package.CreatePart(new Uri($"/xl/{name}.bin", UriKind.Relative), $"application/vnd.ms-office.{name}");
            using (Stream stream = signature.GetStream(FileMode.Create, FileAccess.Write))
            {
                stream.Write(Encoding.UTF8.GetBytes(name));
            }

            project.CreateRelationship(signature.Uri, TargetMode.Internal, type);
        }
    }

    public static string Escape(string value) =>
        value.Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace("\"", "&quot;", StringComparison.Ordinal);

    private static void AddRelatedPart(Package package, PackagePart source, PartSpec spec)
    {
        PackagePart part = AddPart(package, spec.Uri, spec.ContentType, spec.Xml);
        source.CreateRelationship(new Uri(spec.Uri, UriKind.Relative), TargetMode.Internal, spec.RelationshipType, spec.RelationshipId);
        if (spec.Child is { } child)
        {
            AddRelatedPart(package, part, child);
        }
    }

    private static PackagePart AddPart(Package package, string uri, string contentType, string xml)
    {
        PackagePart part = package.CreatePart(new Uri(uri, UriKind.Relative), contentType, CompressionOption.Normal);
        using Stream stream = part.GetStream(FileMode.Create, FileAccess.Write);
        stream.Write(Encoding.UTF8.GetBytes(xml));
        return part;
    }

    /// <summary>A part to add, related from a sheet (by name) or the workbook (null sheet).</summary>
    internal sealed record PartSpec(
        string? Sheet,
        string RelationshipType,
        string ContentType,
        string Uri,
        string Xml,
        string RelationshipId,
        PartSpec? Child);

    private sealed record SheetSpec(string Name, string SheetData, string After, string? State, bool Chart, string Before);
}
