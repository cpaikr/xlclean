namespace XlClean.Core.Extract;

using System.Globalization;
using System.IO.Packaging;
using System.Xml.Linq;
using XlClean.Core.Styles;

/// <summary>One entry of the workbook's sheet list.</summary>
/// <param name="Position">Zero-based position in the sheet list, which <c>localSheetId</c> and <c>activeTab</c> use.</param>
/// <param name="Part">The sheet's part; null when its relationship is external.</param>
/// <param name="Element">The <c>sheet</c> element in the loaded workbook part.</param>
internal sealed record OpenXmlSheet(
    int Position,
    string Name,
    WorkbookSheetKind Kind,
    bool Visible,
    string RelationshipId,
    PackagePart? Part,
    XElement Element)
{
    public WorkbookSheet Info => new(Name, Kind, Visible);
}

/// <summary>A <c>definedName</c> element and what its definition reads.</summary>
internal sealed record OpenXmlDefinedName(XElement Element, DefinedNameInfo Info);

/// <summary>A table part and the sheet that holds it.</summary>
internal sealed record OpenXmlTable(string DisplayName, string? Name, int Sheet, PackagePart Part);

/// <summary>
/// The structure of an .xlsx or .xlsm workbook that extraction reads: sheets, defined names, and
/// tables, straight from the package.
/// </summary>
internal sealed class OpenXmlExtractWorkbook
{
    public const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public const string WorksheetRelationship = RelationshipNamespace + "/worksheet";
    public const string ChartsheetRelationship = RelationshipNamespace + "/chartsheet";
    public const string DialogsheetRelationship = RelationshipNamespace + "/dialogsheet";
    public const string MacrosheetRelationship = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet";
    public const string InternationalMacrosheetRelationship = "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet";
    public const string TableRelationship = RelationshipNamespace + "/table";
    public const string SharedStringsRelationship = RelationshipNamespace + "/sharedStrings";
    public const string ExternalLinkRelationship = RelationshipNamespace + "/externalLink";
    public const string PivotCacheDefinitionRelationship = RelationshipNamespace + "/pivotCacheDefinition";
    public const string PivotTableRelationship = RelationshipNamespace + "/pivotTable";
    public const string CalculationChainRelationship = RelationshipNamespace + "/calcChain";
    public const string VolatileDependenciesRelationship = RelationshipNamespace + "/volatileDependencies";
    public const string RevisionHeadersRelationship = RelationshipNamespace + "/revisionHeaders";
    public const string HyperlinkRelationship = RelationshipNamespace + "/hyperlink";
    public const string ExtendedPropertiesRelationship = RelationshipNamespace + "/extended-properties";
    public const string VbaProjectRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

    public static readonly XNamespace Main = OpenXmlStyleReader.MainNamespace;
    public static readonly XNamespace Relationships = RelationshipNamespace;

    /// <summary>The Excel 2013 SpreadsheetML extension namespace ([MS-XLSX] 2.6, x15).</summary>
    public static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    private OpenXmlExtractWorkbook(
        PackagePart workbookPart,
        XDocument document,
        IReadOnlyList<OpenXmlSheet> sheets,
        IReadOnlyList<OpenXmlDefinedName> names,
        IReadOnlyList<OpenXmlTable> tables)
    {
        WorkbookPart = workbookPart;
        Document = document;
        Sheets = sheets;
        Names = names;
        Tables = tables;
    }

    public PackagePart WorkbookPart { get; }

    /// <summary>Gets the workbook part, loaded with its whitespace so it can be edited and saved.</summary>
    public XDocument Document { get; }

    public IReadOnlyList<OpenXmlSheet> Sheets { get; }

    public IReadOnlyList<OpenXmlDefinedName> Names { get; }

    public IReadOnlyList<OpenXmlTable> Tables { get; }

    public static OpenXmlExtractWorkbook Read(Package package)
    {
        PackagePart workbookPart = OpenXmlStyleReader.GetWorkbookPart(package);
        XDocument document = OpenXmlPartXml.Load(workbookPart);
        XElement root = document.Root ?? throw new InvalidDataException("The workbook part has no root element.");
        if (root.Name != Main + "workbook")
        {
            throw ExtractFailureException.Unsupported(
                $"The workbook part is '{root.Name}', not a transitional SpreadsheetML workbook.");
        }

        List<OpenXmlSheet> sheets = [];
        foreach (XElement element in root.Element(Main + "sheets")?.Elements(Main + "sheet") ?? [])
        {
            string name = (string?)element.Attribute("name") ?? throw new InvalidDataException("A workbook sheet has no name.");
            string relationshipId = (string?)element.Attribute(Relationships + "id") ??
                throw new InvalidDataException($"Sheet '{name}' has no relationship id.");
            if (!workbookPart.RelationshipExists(relationshipId))
            {
                throw new InvalidDataException($"Sheet relationship '{relationshipId}' does not exist.");
            }

            PackageRelationship relationship = workbookPart.GetRelationship(relationshipId);
            PackagePart? part = null;
            if (relationship.TargetMode == TargetMode.Internal)
            {
                Uri partUri = PackUriHelper.ResolvePartUri(workbookPart.Uri, relationship.TargetUri);
                part = package.PartExists(partUri)
                    ? package.GetPart(partUri)
                    : throw new InvalidDataException($"Sheet '{name}' has no part.");
            }

            string state = (string?)element.Attribute("state") ?? "visible";
            sheets.Add(new OpenXmlSheet(
                sheets.Count,
                name,
                KindOf(relationship.RelationshipType, part),
                state == "visible",
                relationshipId,
                part,
                element));
        }

        if (sheets.Count == 0)
        {
            throw new InvalidDataException("The workbook has no sheets.");
        }

        List<OpenXmlDefinedName> names = [];
        foreach (XElement element in root.Element(Main + "definedNames")?.Elements(Main + "definedName") ?? [])
        {
            string name = (string?)element.Attribute("name") ?? throw new InvalidDataException("A defined name has no name.");
            int? localSheet = null;
            if ((string?)element.Attribute("localSheetId") is { } local)
            {
                localSheet = int.TryParse(local, NumberStyles.None, CultureInfo.InvariantCulture, out int position) &&
                    position < sheets.Count
                        ? position
                        : throw new InvalidDataException($"Defined name '{name}' is local to sheet {local}, which does not exist.");
            }

            names.Add(new OpenXmlDefinedName(
                element,
                new DefinedNameInfo(name, localSheet, OpenXmlFormulaScanner.Scan(element.Value, definedName: true))));
        }

        List<OpenXmlTable> tables = [];
        foreach (OpenXmlSheet sheet in sheets.Where(sheet => sheet.Kind == WorkbookSheetKind.Worksheet && sheet.Part is not null))
        {
            foreach (PackagePart tablePart in OpenXmlStyleReader.GetRelatedParts(sheet.Part!, TableRelationship))
            {
                XElement table = OpenXmlPartXml.Load(tablePart).Root ??
                    throw new InvalidDataException($"Table part '{tablePart.Uri}' has no root element.");
                if (table.Name != Main + "table")
                {
                    throw ExtractFailureException.Unsupported(
                        $"Table part '{tablePart.Uri}' is '{table.Name}', not a transitional SpreadsheetML table.");
                }

                string displayName = (string?)table.Attribute("displayName") ?? (string?)table.Attribute("name") ??
                    throw new InvalidDataException($"Table part '{tablePart.Uri}' has no name.");
                tables.Add(new OpenXmlTable(displayName, (string?)table.Attribute("name"), sheet.Position, tablePart));
            }
        }

        return new OpenXmlExtractWorkbook(
            workbookPart,
            document,
            sheets.AsReadOnly(),
            names.AsReadOnly(),
            tables.AsReadOnly());
    }

    /// <summary>Builds the taint model for removing <paramref name="removedSheets"/>.</summary>
    /// <param name="removedSheets">Positions of the sheets the output will not have.</param>
    /// <param name="spillAnchorsFrozen">Whether every use of the spill operator is tainted.</param>
    /// <param name="userFunctionsRemoved">Whether the VBA project is removed, so calls to functions Excel does not define freeze.</param>
    /// <param name="keptRanges">The kept range of each limited sheet, by workbook position.</param>
    public ExtractTaintModel CreateModel(
        IEnumerable<int> removedSheets,
        bool spillAnchorsFrozen = false,
        bool userFunctionsRemoved = false,
        IReadOnlyDictionary<int, CellArea>? keptRanges = null)
    {
        List<TableInfo> tables = [];
        foreach (OpenXmlTable table in Tables)
        {
            tables.Add(new TableInfo(table.DisplayName, table.Sheet));
            if (table.Name is { } name && !name.Equals(table.DisplayName, StringComparison.OrdinalIgnoreCase))
            {
                tables.Add(new TableInfo(name, table.Sheet));
            }
        }

        return new ExtractTaintModel(
            [.. Sheets.Select(sheet => sheet.Name)],
            removedSheets,
            [.. Names.Select(name => name.Info)],
            tables,
            spillAnchorsFrozen,
            userFunctionsRemoved,
            keptRanges);
    }

    /// <summary>The source URI of the package root's relationships.</summary>
    public static Uri PackageRoot { get; } = new("/", UriKind.Relative);

    /// <summary>
    /// Every part reachable from the package root over internal relationships, by URI.
    /// </summary>
    /// <param name="package">The package to walk.</param>
    /// <param name="skip">
    /// Relationships not to follow, by the URI of the part that holds them (<see cref="PackageRoot"/>
    /// for the root) and their id.
    /// </param>
    public static HashSet<Uri> ReachableParts(Package package, IReadOnlySet<(Uri Source, string Id)>? skip = null)
    {
        HashSet<Uri> reachable = [];
        Queue<PackageRelationship> pending = new(package.GetRelationships());
        Queue<Uri> sources = new(pending.Select(_ => PackageRoot));
        while (pending.Count > 0)
        {
            PackageRelationship relationship = pending.Dequeue();
            Uri source = sources.Dequeue();
            if (relationship.TargetMode != TargetMode.Internal || skip?.Contains((source, relationship.Id)) == true)
            {
                continue;
            }

            Uri target = PackUriHelper.ResolvePartUri(source, relationship.TargetUri);
            if (!package.PartExists(target) || !reachable.Add(target))
            {
                continue;
            }

            foreach (PackageRelationship next in package.GetPart(target).GetRelationships())
            {
                pending.Enqueue(next);
                sources.Enqueue(target);
            }
        }

        return reachable;
    }

    private static WorkbookSheetKind KindOf(string relationshipType, PackagePart? part) =>
        relationshipType switch
        {
            WorksheetRelationship when part is not null => WorkbookSheetKind.Worksheet,
            ChartsheetRelationship => WorkbookSheetKind.ChartSheet,
            DialogsheetRelationship => WorkbookSheetKind.DialogSheet,
            MacrosheetRelationship or InternationalMacrosheetRelationship => WorkbookSheetKind.MacroSheet,
            _ => WorkbookSheetKind.Other,
        };
}
