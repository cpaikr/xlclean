namespace XlClean.Core.Extract;

/// <summary>A sheet prefix a formula reads: one sheet, or a 3-D span from first to last.</summary>
/// <param name="First">The sheet name, or the first sheet of a 3-D span.</param>
/// <param name="Last">The last sheet of a 3-D span; null for a single sheet.</param>
internal sealed record SheetSpan(string First, string? Last);

/// <summary>
/// An identifier a formula uses that may be a defined name or a table, optionally qualified by
/// a sheet (<c>Sheet1!Name</c>).
/// </summary>
/// <param name="Sheet">The qualifying sheet name, or null when unqualified.</param>
/// <param name="Name">The identifier as written.</param>
/// <param name="WorkbookLevel">
/// Qualified by this workbook (<c>[0]!Name</c>), so it means the workbook-level name even where a
/// sheet-level name of the same name exists.
/// </param>
internal sealed record NameReference(string? Sheet, string Name, bool WorkbookLevel = false);

/// <summary>
/// What one formula reads, independent of how the format stores it. A text scanner (OpenXML) or
/// a token walker (.xlsb) produces it; <see cref="ExtractTaintModel"/> judges it.
/// </summary>
internal sealed class FormulaReferences
{
    private FormulaReferences(
        IReadOnlyList<SheetSpan> sheets,
        IReadOnlyList<NameReference> names,
        IReadOnlyList<string> tables,
        IReadOnlyList<int> nameIndexes,
        bool readsExternalWorkbook,
        bool callsIndirect,
        bool callsUserFunction,
        bool usesSpill,
        bool isUnreadable)
    {
        Sheets = sheets;
        Names = names;
        Tables = tables;
        NameIndexes = nameIndexes;
        ReadsExternalWorkbook = readsExternalWorkbook;
        CallsIndirect = callsIndirect;
        CallsUserFunction = callsUserFunction;
        UsesSpill = usesSpill;
        IsUnreadable = isUnreadable;
    }

    /// <summary>Gets the result for a formula that could not be fully read.</summary>
    public static FormulaReferences Unreadable { get; } = new([], [], [], [], false, false, false, false, true);

    /// <summary>Gets the result for a formula that reads nothing outside its own sheet.</summary>
    public static FormulaReferences None { get; } = new([], [], [], [], false, false, false, false, false);

    /// <summary>Gets the sheet prefixes of this workbook the formula reads.</summary>
    public IReadOnlyList<SheetSpan> Sheets { get; }

    /// <summary>Gets the identifiers that may be defined names or tables.</summary>
    public IReadOnlyList<NameReference> Names { get; }

    /// <summary>Gets the table names of structured references.</summary>
    public IReadOnlyList<string> Tables { get; }

    /// <summary>
    /// Gets the defined names the formula uses by position in the workbook's name list, as the
    /// .xlsb token walker reports them; a position outside the list taints the formula.
    /// </summary>
    public IReadOnlyList<int> NameIndexes { get; }

    /// <summary>Gets a value indicating whether the formula reads another workbook.</summary>
    public bool ReadsExternalWorkbook { get; }

    /// <summary>
    /// Gets a value indicating whether the formula calls <c>INDIRECT</c> or another function whose
    /// result depends on the set of sheets (<c>SHEET</c>, <c>SHEETS</c>, <c>GET.WORKBOOK</c>,
    /// <c>GET.CELL</c>, <c>EVALUATE</c>, <c>TEXTREF</c>, <c>GET.DOCUMENT</c>, <c>NAMES</c>,
    /// <c>GET.DEF</c>).
    /// </summary>
    public bool CallsIndirect { get; }

    /// <summary>
    /// Gets a value indicating whether the formula calls a function Excel does not define itself:
    /// a VBA user-defined function, or an add-in function, which looks the same
    /// (<see cref="ExcelFunctionNames"/>).
    /// </summary>
    public bool CallsUserFunction { get; }

    /// <summary>
    /// Gets a value indicating whether the formula uses the spill operator (<c>A1#</c>, stored as
    /// <c>_xlfn.ANCHORARRAY</c>), which reads whatever range a dynamic-array formula spills.
    /// </summary>
    public bool UsesSpill { get; }

    /// <summary>
    /// Gets a value indicating whether part of the formula could not be classified, so what it
    /// reads is unknown.
    /// </summary>
    public bool IsUnreadable { get; }

    /// <summary>Collects references while a formula is read.</summary>
    internal sealed class Builder
    {
        private readonly List<SheetSpan> sheets = [];
        private readonly List<NameReference> names = [];
        private readonly List<string> tables = [];
        private readonly List<int> nameIndexes = [];
        private bool readsExternalWorkbook;
        private bool callsIndirect;
        private bool callsUserFunction;
        private bool usesSpill;

        public void AddSheet(SheetSpan sheet) => sheets.Add(sheet);

        public void AddName(NameReference name) => names.Add(name);

        public void AddTable(string table) => tables.Add(table);

        public void AddNameIndex(int index) => nameIndexes.Add(index);

        public void MarkExternal() => readsExternalWorkbook = true;

        public void MarkIndirect() => callsIndirect = true;

        public void MarkUserFunction() => callsUserFunction = true;

        public void MarkSpill() => usesSpill = true;

        public FormulaReferences Build() =>
            sheets.Count == 0 && names.Count == 0 && tables.Count == 0 && nameIndexes.Count == 0 &&
            !readsExternalWorkbook && !callsIndirect && !callsUserFunction && !usesSpill
                ? None
                : new FormulaReferences(
                    sheets.AsReadOnly(),
                    names.AsReadOnly(),
                    tables.AsReadOnly(),
                    nameIndexes.AsReadOnly(),
                    readsExternalWorkbook,
                    callsIndirect,
                    callsUserFunction,
                    usesSpill,
                    isUnreadable: false);
    }
}
