namespace XlClean.Core.Extract;

using System.Buffers.Binary;
using System.IO.Packaging;

/// <summary>One BrtBundleSh entry of the workbook part.</summary>
/// <param name="Position">Zero-based position, which BrtName.itab, Xti, and BrtBookView use.</param>
/// <param name="Part">The sheet's part; null when its relationship is external.</param>
internal sealed record XlsbSheet(int Position, string Name, WorkbookSheetKind Kind, bool Visible, string RelationshipId, PackagePart? Part)
{
    public WorkbookSheet Info => new(Name, Kind, Visible);
}

/// <summary>One BrtName record and where its formula sits.</summary>
/// <param name="RecordIndex">Index of the record in <see cref="XlsbExtractWorkbook.Records"/>.</param>
internal sealed record XlsbName(int RecordIndex, XlsbFormulaSpan Formula, DefinedNameInfo Info);

/// <summary>A table part, its BrtBeginList identifier, and the sheet that holds it.</summary>
internal sealed record XlsbTable(string DisplayName, string? Name, uint ListId, int Sheet, PackagePart Part);

/// <summary>What a supporting link (2.1.7.61 SUP) of the externals section is.</summary>
internal enum XlsbSupportingLinkKind
{
    /// <summary>BrtSupSelf: this workbook.</summary>
    Self,

    /// <summary>BrtSupBookSrc: another workbook, through an externalLink part.</summary>
    ExternalWorkbook,

    /// <summary>BrtSupSame: this workbook, for DDE-style unresolved references.</summary>
    Same,

    /// <summary>BrtSupAddin: add-in functions.</summary>
    Addin,
}

/// <summary>A supporting link and, for another workbook, its relationship id.</summary>
internal sealed record XlsbSupportingLink(XlsbSupportingLinkKind Kind, string? RelationshipId);

/// <summary>
/// An Xti (2.5.173): a supporting link and the first and last sheet it names. −2 means the
/// workbook itself and −1 a sheet that is not found, as the spec says and Excel writes (a deleted
/// sheet's Xti becomes −1, −1).
/// </summary>
internal readonly record struct XlsbXti(uint SupportingLink, int FirstSheet, int LastSheet)
{
    public const int WorkbookLevel = -2;
    public const int SheetNotFound = -1;
}

/// <summary>
/// The structure of an .xlsb workbook that extraction reads: sheets, defined names, supporting
/// links and the Xti array, and tables, straight from the package.
/// </summary>
internal sealed class XlsbExtractWorkbook
{
    public const string ChartsheetRelationship = OpenXmlExtractWorkbook.ChartsheetRelationship;
    public const string PivotTableRelationship = OpenXmlExtractWorkbook.PivotTableRelationship;
    public const string PivotCacheDefinitionRelationship = OpenXmlExtractWorkbook.PivotCacheDefinitionRelationship;

    private const string WorksheetContentType = "application/vnd.ms-excel.worksheet";

    // BrtName.fProc (2.4.718): four more strings follow the comment.
    private const uint ProcedureFlag = 0x8;

    private const uint WorkbookScope = uint.MaxValue;

    // Excel writes the spill operator A1# as PtgName to this hidden future-function name, the
    // reference, and PtgFuncVar(2, 0x00FF) (Excel 16, 2026-12-14). The name itself is #NAME?.
    private const string SpillFunction = "_xlfn.ANCHORARRAY";

    // BrtName (2.4.718) fFutureFunction, bit 17 of the flags.
    private const uint FutureFunctionFlag = 0x0002_0000;

    // SHEET and SHEETS reach the formula grammar only as future-function names.
    private static readonly HashSet<string> SheetDependentFutureFunctions =
        new(["_xlfn.SHEET", "_xlfn.SHEETS"], StringComparer.OrdinalIgnoreCase);

    private readonly Dictionary<uint, XlsbTable> tablesById;
    private readonly HashSet<int> spillFunctionNames;
    private readonly HashSet<int> futureFunctionNames;

    private XlsbExtractWorkbook(
        PackagePart workbookPart,
        List<Biff12Record> records,
        IReadOnlyList<XlsbSheet> sheets,
        IReadOnlyList<XlsbName> names,
        IReadOnlyList<XlsbSupportingLink> supportingLinks,
        IReadOnlyList<XlsbXti> xtis,
        IReadOnlyList<XlsbTable> tables,
        Dictionary<uint, XlsbTable> tablesById,
        HashSet<int> spillFunctionNames,
        HashSet<int> futureFunctionNames)
    {
        WorkbookPart = workbookPart;
        Records = records;
        Sheets = sheets;
        Names = names;
        SupportingLinks = supportingLinks;
        Xtis = xtis;
        Tables = tables;
        this.tablesById = tablesById;
        this.spillFunctionNames = spillFunctionNames;
        this.futureFunctionNames = futureFunctionNames;
    }

    public PackagePart WorkbookPart { get; }

    /// <summary>Gets every record of the workbook part, in order.</summary>
    public List<Biff12Record> Records { get; }

    public IReadOnlyList<XlsbSheet> Sheets { get; }

    /// <summary>Gets the BrtName records in order; a PtgName's one-based nameindex points here.</summary>
    public IReadOnlyList<XlsbName> Names { get; }

    public IReadOnlyList<XlsbSupportingLink> SupportingLinks { get; }

    public IReadOnlyList<XlsbXti> Xtis { get; }

    public IReadOnlyList<XlsbTable> Tables { get; }

    /// <summary>Reads the workbook part and the table parts of every worksheet.</summary>
    /// <exception cref="ExtractFailureException">The workbook part holds a record type this tool does not know.</exception>
    public static XlsbExtractWorkbook Read(Package package, CancellationToken cancellationToken)
    {
        PackagePart workbookPart = XlsbPackage.GetWorkbookPart(package);
        List<Biff12Record> records = XlsbPackage.ReadAllRecords(workbookPart, cancellationToken);

        List<XlsbSheet> sheets = [];
        List<(int RecordIndex, uint Flags, uint Scope, string Name, XlsbFormulaSpan Formula)> nameRecords = [];
        List<XlsbSupportingLink> supportingLinks = [];
        List<XlsbXti>? xtis = null;
        for (int index = 0; index < records.Count; index++)
        {
            Biff12Record record = records[index];
            if (record.Type == XlsbExtractRecords.BeginDataModel)
            {
                throw ExtractFailureException.DataModel();
            }

            if (record.Type == XlsbExtractRecords.UserBookView)
            {
                // BrtUserBookView (2.4.858) names its active sheet by BrtBundleSh.iTabID, and each
                // sheet keeps its part of the view in records this tool does not rewrite.
                throw ExtractFailureException.Unsupported(
                    "The workbook has custom views, which refer to sheets in a form this tool does not rewrite.");
            }

            if (!XlsbExtractRecords.IsWorkbookRecord(record.Type))
            {
                throw XlsbExtractRecords.UnknownRecord(record.Type, "The workbook part");
            }

            XlsbExtractRecords.RequireKnownFutureRecordHeader(record, "The workbook part");
            switch (record.Type)
            {
                case XlsbExtractRecords.BeginWebPubItems:
                    index = EndOfWebPublishItems(records, index);
                    break;

                case XlsbExtractRecords.BundleSheet:
                    sheets.Add(ReadSheet(package, workbookPart, record, sheets.Count));
                    break;

                case XlsbExtractRecords.Name:
                    nameRecords.Add(ReadName(record, index));
                    break;

                case XlsbExtractRecords.SupSelf:
                    supportingLinks.Add(new XlsbSupportingLink(XlsbSupportingLinkKind.Self, null));
                    break;

                case XlsbExtractRecords.SupBookSrc:
                    // BrtSupBookSrc (2.4.813): strRelID.
                    supportingLinks.Add(new XlsbSupportingLink(
                        XlsbSupportingLinkKind.ExternalWorkbook,
                        record.ReadWideString(0, out _) ?? throw new InvalidDataException("A link to another workbook has no relationship id.")));
                    break;

                case XlsbExtractRecords.SupSame:
                    supportingLinks.Add(new XlsbSupportingLink(XlsbSupportingLinkKind.Same, null));
                    break;

                case XlsbExtractRecords.SupAddin:
                    supportingLinks.Add(new XlsbSupportingLink(XlsbSupportingLinkKind.Addin, null));
                    break;

                case XlsbExtractRecords.ExternSheet:
                    xtis = xtis is null
                        ? ReadXtis(record)
                        : throw new InvalidDataException("The workbook part has more than one BrtExternSheet record.");
                    break;
            }
        }

        if (sheets.Count == 0)
        {
            throw new InvalidDataException("The workbook has no sheets.");
        }

        List<XlsbTable> tables = [];
        foreach (XlsbSheet sheet in sheets.Where(sheet => sheet.Kind == WorkbookSheetKind.Worksheet))
        {
            foreach (PackagePart tablePart in XlsbPackage.GetRelatedParts(sheet.Part!, XlsbPackage.TableRelationship))
            {
                tables.Add(ReadTable(tablePart, sheet.Position, cancellationToken));
            }
        }

        Dictionary<uint, XlsbTable> tablesById = [];
        foreach (XlsbTable table in tables)
        {
            if (!tablesById.TryAdd(table.ListId, table))
            {
                throw new InvalidDataException("Two tables of the workbook share an identifier.");
            }
        }

        // Zero-based positions of the spill function's name, which PtgName indices one-based name.
        HashSet<int> spillFunctionNames = [.. nameRecords
            .Select((name, index) => (name, index))
            .Where(pair => pair.name.Scope == WorkbookScope && string.Equals(pair.name.Name, SpillFunction, StringComparison.OrdinalIgnoreCase))
            .Select(pair => pair.index)];

        // Zero-based positions of the workbook-level names of future functions, the only names a
        // call to function 0x00FF may use without calling a user-defined function. Excel sets
        // fFutureFunction on LET and LAMBDA parameters (_xlpm.) too, so the prefix decides.
        HashSet<int> futureFunctionNames = [.. nameRecords
            .Select((name, index) => (name, index))
            .Where(pair => pair.name.Scope == WorkbookScope &&
                (pair.name.Flags & FutureFunctionFlag) != 0 &&
                ExcelFunctionNames.IsFutureFunction(pair.name.Name))
            .Select(pair => pair.index)];

        XlsbExtractWorkbook workbook = new(
            workbookPart,
            records,
            sheets.AsReadOnly(),
            [],
            supportingLinks.AsReadOnly(),
            (xtis ?? []).AsReadOnly(),
            tables.AsReadOnly(),
            tablesById,
            spillFunctionNames,
            futureFunctionNames);

        List<XlsbName> names = [];
        foreach ((int recordIndex, uint _, uint scope, string name, XlsbFormulaSpan formula) in nameRecords)
        {
            int? localSheet = scope == WorkbookScope
                ? null
                : scope < sheets.Count
                    ? (int)scope
                    : throw new InvalidDataException($"Defined name '{name}' is local to sheet {scope}, which does not exist.");
            // An empty definition, such as a macro name's, refers to nothing. An empty cell formula
            // stays unreadable.
            FormulaReferences references = SheetDependentFutureFunctions.Contains(name)
                ? SheetDependent()
                : formula.RgceLength == 0
                    ? FormulaReferences.None
                    : workbook.References(XlsbTokens.Walk(formula.Tokens(records[recordIndex])), nameCount: nameRecords.Count);
            names.Add(new XlsbName(recordIndex, formula, new DefinedNameInfo(name, localSheet, references)));
        }

        return new XlsbExtractWorkbook(
            workbookPart,
            records,
            workbook.Sheets,
            names.AsReadOnly(),
            workbook.SupportingLinks,
            workbook.Xtis,
            workbook.Tables,
            tablesById,
            spillFunctionNames,
            futureFunctionNames);
    }

    /// <summary>
    /// Finds the end of the workbook's web-publish item group: BrtBeginWebPubItems (2.4.305),
    /// then pairs of BrtBeginWebPubItem (2.4.304) and BrtEndWebPubItem, each an empty collection,
    /// then BrtEndWebPubItems. The transform drops the whole group.
    /// </summary>
    /// <returns>The index of BrtEndWebPubItems.</returns>
    /// <exception cref="ExtractFailureException">The group holds another record.</exception>
    public static int EndOfWebPublishItems(List<Biff12Record> records, int begin)
    {
        int index = begin + 1;
        while (index < records.Count && records[index].Type == XlsbExtractRecords.BeginWebPubItem)
        {
            if (index + 1 >= records.Count || records[index + 1].Type != XlsbExtractRecords.EndWebPubItem)
            {
                break;
            }

            index += 2;
        }

        if (index >= records.Count)
        {
            throw new InvalidDataException("The web-publish item group of the workbook part is not closed.");
        }

        return records[index].Type == XlsbExtractRecords.EndWebPubItems
            ? index
            : throw XlsbExtractRecords.UnknownRecord(records[index].Type, "The web-publish item group of the workbook part");
    }

    /// <summary>Builds the taint model for removing <paramref name="removedSheets"/>.</summary>
    /// <param name="removedSheets">Positions of the sheets the output will not have.</param>
    /// <param name="spillAnchorsFrozen">Whether every use of the spill operator is tainted.</param>
    /// <param name="userFunctionsRemoved">Whether the VBA project is removed, so calls to functions Excel does not define freeze.</param>
    /// <param name="keptRanges">The kept range of each limited sheet, by position; none by default.</param>
    public ExtractTaintModel CreateModel(
        IEnumerable<int> removedSheets,
        bool spillAnchorsFrozen = false,
        bool userFunctionsRemoved = false,
        IReadOnlyDictionary<int, CellArea>? keptRanges = null)
    {
        List<TableInfo> tables = [];
        foreach (XlsbTable table in Tables)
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

    /// <summary>
    /// What a walked formula reads, in the terms of the taint model. A token this workbook cannot
    /// resolve (an Xti or name out of range, a sheet that is not found, a link kind with no sheet
    /// meaning) makes the formula unreadable, so a cell is frozen and a location fails the file.
    /// </summary>
    public FormulaReferences References(XlsbTokens tokens) => References(tokens, Names.Count);

    /// <summary>Resolves an Xti to sheet positions in this workbook.</summary>
    /// <returns>The link kind and, for this workbook with real sheets, the first and last position.</returns>
    public (XlsbSupportingLinkKind? Kind, int First, int Last) ResolveXti(int ixti)
    {
        if (ixti < 0 || ixti >= Xtis.Count || Xtis[ixti].SupportingLink >= SupportingLinks.Count)
        {
            return (null, XlsbXti.SheetNotFound, XlsbXti.SheetNotFound);
        }

        XlsbXti xti = Xtis[ixti];
        return (SupportingLinks[(int)xti.SupportingLink].Kind, xti.FirstSheet, xti.LastSheet);
    }

    /// <summary>The table a PtgList names, by BrtBeginList.idList.</summary>
    public XlsbTable? FindTable(uint listId) => tablesById.GetValueOrDefault(listId);

    /// <summary>Gets a value indicating whether an Xti names real sheets of this workbook.</summary>
    public bool IsSheetRange(int first, int last) => first >= 0 && last >= 0 && first < Sheets.Count && last < Sheets.Count;

    private static FormulaReferences SheetDependent()
    {
        FormulaReferences.Builder builder = new();
        builder.MarkIndirect();
        return builder.Build();
    }

    private FormulaReferences References(XlsbTokens tokens, int nameCount)
    {
        if (tokens.IsUnreadable || tokens.SharedRow is not null)
        {
            return FormulaReferences.Unreadable;
        }

        FormulaReferences.Builder builder = new();
        int futureFunctionUses = 0;
        foreach (XlsbSheetToken token in tokens.Sheets)
        {
            (XlsbSupportingLinkKind? kind, int first, int last) = ResolveXti(token.Ixti);
            if (kind == XlsbSupportingLinkKind.ExternalWorkbook)
            {
                builder.MarkExternal();
                continue;
            }

            if (kind != XlsbSupportingLinkKind.Self || !IsSheetRange(first, last))
            {
                return FormulaReferences.Unreadable;
            }

            if (token.ListId is { } listId)
            {
                // A PtgList's ixti is the Xti of the sheet that holds the table.
                if (FindTable(listId) is not { } table || first != last || table.Sheet != first)
                {
                    return FormulaReferences.Unreadable;
                }

                builder.AddTable(table.DisplayName);
                continue;
            }

            builder.AddSheet(new SheetSpan(Sheets[first].Name, first == last ? null : Sheets[last].Name));
        }

        // The Xti of every 3-D area was resolved with the sheet tokens above.
        foreach (XlsbAreaToken area in tokens.Areas)
        {
            SheetSpan? span = null;
            if (area.Ixti is { } ixti)
            {
                (XlsbSupportingLinkKind? kind, int first, int last) = ResolveXti(ixti);
                if (kind == XlsbSupportingLinkKind.ExternalWorkbook)
                {
                    continue;
                }

                span = new SheetSpan(Sheets[first].Name, first == last ? null : Sheets[last].Name);
            }

            builder.AddArea(new AreaReference(span, area.First, area.Last));
        }

        if (tokens.ReachesPastArguments)
        {
            builder.MarkReachesPastArguments();
        }

        if (tokens.UsesComputedRange)
        {
            builder.MarkComputedRange();
        }

        foreach (XlsbNameToken token in tokens.Names)
        {
            if (token.Ixti is { } ixti)
            {
                // Excel writes a sheet-qualified local name of this workbook as a PtgNameX through
                // the workbook-level Xti of BrtSupSelf, with the BrtName index; the spec reserves
                // PtgNameX for other workbooks.
                (XlsbSupportingLinkKind? kind, int first, int last) = ResolveXti(ixti);
                if (kind == XlsbSupportingLinkKind.ExternalWorkbook)
                {
                    builder.MarkExternal();
                    continue;
                }

                if (kind != XlsbSupportingLinkKind.Self || first != XlsbXti.WorkbookLevel || last != XlsbXti.WorkbookLevel)
                {
                    return FormulaReferences.Unreadable;
                }
            }

            if (token.NameIndex == 0 || token.NameIndex > nameCount)
            {
                return FormulaReferences.Unreadable;
            }

            builder.AddNameIndex((int)token.NameIndex - 1);
            if (spillFunctionNames.Contains((int)token.NameIndex - 1))
            {
                builder.MarkSpill();
            }

            futureFunctionUses += futureFunctionNames.Contains((int)token.NameIndex - 1) ? 1 : 0;
        }

        if (tokens.CallsSheetDependentFunction)
        {
            builder.MarkIndirect();
        }

        // Each call by name uses one name token for its function. Which token a call uses is not
        // tracked: that needs every built-in function's parameter count. A future-function name
        // appears only as the function of a call, so more calls than such names means at least
        // one call is to a function Excel does not define. Fewer cannot hide one. A call through
        // an expression instead of a name, as when a LAMBDA is called in place, counts as
        // user-defined, which can only freeze more.
        if (tokens.NameCalls > futureFunctionUses)
        {
            builder.MarkUserFunction();
        }

        return builder.Build();
    }

    private static XlsbSheet ReadSheet(Package package, PackagePart workbookPart, Biff12Record record, int position)
    {
        // BrtBundleSh (2.4.316): hsState (4), iTabID (4), strRelID, strName.
        uint state = record.ReadUInt32(0);
        string relationshipId = record.ReadWideString(8, out int nameOffset) ??
            throw new InvalidDataException("A workbook sheet has no relationship id.");
        string name = record.ReadWideString(nameOffset, out int end) ??
            throw new InvalidDataException("A workbook sheet has no name.");
        if (end != record.Data.Length || state > 2)
        {
            throw new InvalidDataException($"Sheet '{name}' has a malformed BrtBundleSh record.");
        }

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

        WorkbookSheetKind kind = relationship.RelationshipType switch
        {
            OpenXmlExtractWorkbook.WorksheetRelationship
                when part is not null && string.Equals(part.ContentType, WorksheetContentType, StringComparison.OrdinalIgnoreCase)
                => WorkbookSheetKind.Worksheet,
            ChartsheetRelationship => WorkbookSheetKind.ChartSheet,
            OpenXmlExtractWorkbook.DialogsheetRelationship => WorkbookSheetKind.DialogSheet,
            OpenXmlExtractWorkbook.MacrosheetRelationship or OpenXmlExtractWorkbook.InternationalMacrosheetRelationship
                => WorkbookSheetKind.MacroSheet,
            _ => WorkbookSheetKind.Other,
        };

        return new XlsbSheet(position, name, kind, state == 0, relationshipId, part);
    }

    internal static (int RecordIndex, uint Flags, uint Scope, string Name, XlsbFormulaSpan Formula) ReadName(Biff12Record record, int recordIndex)
    {
        // BrtName (2.4.718): flags (4), chKey (1), itab (4), name (XLNameWideString),
        // formula (NameParsedFormula, 2.5.98.12), comment (XLNullableWideString), and with fProc
        // four more XLNullableWideStrings.
        uint flags = record.ReadUInt32(0);
        uint scope = record.ReadUInt32(5);
        string name = record.ReadWideString(9, out int formulaOffset) ??
            throw new InvalidDataException("A defined name has no name.");
        XlsbFormulaSpan formula = XlsbFormulaSpan.Read(record, formulaOffset);
        _ = record.ReadWideString(formula.End, out int end);
        if ((flags & ProcedureFlag) != 0)
        {
            for (int index = 0; index < 4; index++)
            {
                _ = record.ReadWideString(end, out end);
            }
        }

        if (end != record.Data.Length)
        {
            throw new InvalidDataException($"Defined name '{name}' has a malformed BrtName record.");
        }

        return (recordIndex, flags, scope, name, formula);
    }

    private static List<XlsbXti> ReadXtis(Biff12Record record)
    {
        // BrtExternSheet (2.4.672): cXti (4), then Xti (2.5.173) entries of externalLink (4),
        // firstSheet (4, signed), lastSheet (4, signed).
        uint count = record.ReadUInt32(0);
        if (4L + (count * 12L) != record.Data.Length)
        {
            throw new InvalidDataException("The BrtExternSheet record does not match its count.");
        }

        List<XlsbXti> xtis = new((int)count);
        for (int index = 0; index < count; index++)
        {
            ReadOnlySpan<byte> entry = record.Data.AsSpan(4 + (index * 12), 12);
            xtis.Add(new XlsbXti(
                BinaryPrimitives.ReadUInt32LittleEndian(entry),
                BinaryPrimitives.ReadInt32LittleEndian(entry[4..]),
                BinaryPrimitives.ReadInt32LittleEndian(entry[8..])));
        }

        return xtis;
    }

    private static XlsbTable ReadTable(PackagePart part, int sheet, CancellationToken cancellationToken)
    {
        Biff12Record? list = null;
        foreach (Biff12Record record in XlsbPackage.ReadAllRecords(part, cancellationToken))
        {
            if (record.Type == XlsbExtractRecords.BeginList)
            {
                list = list is null ? record : throw new InvalidDataException($"Table part '{part.Uri}' has more than one table.");
            }
        }

        // BrtBeginList (2.4.100): rfxList (16), lt (4), idList (4), ... stName at 64, stDisplayName.
        Biff12Record begin = list ?? throw new InvalidDataException($"Table part '{part.Uri}' has no BrtBeginList record.");
        uint listId = begin.ReadUInt32(20);
        string? name = begin.ReadWideString(64, out int displayNameOffset);
        string displayName = begin.ReadWideString(displayNameOffset, out _) ?? name ??
            throw new InvalidDataException($"Table part '{part.Uri}' has no name.");
        return new XlsbTable(displayName, name, listId, sheet, part);
    }
}
