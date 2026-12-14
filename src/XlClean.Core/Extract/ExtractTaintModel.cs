namespace XlClean.Core.Extract;

/// <summary>A defined name of the workbook, with what its definition reads.</summary>
/// <param name="Name">The name as defined.</param>
/// <param name="LocalSheet">The workbook position of the sheet it is local to; null for a workbook-level name.</param>
/// <param name="References">What its definition reads.</param>
internal sealed record DefinedNameInfo(string Name, int? LocalSheet, FormulaReferences References);

/// <summary>A table of the workbook and the sheet that holds it.</summary>
internal sealed record TableInfo(string Name, int Sheet);

/// <summary>How a formula relates to the sheets being removed.</summary>
/// <param name="Tainted">
/// It reads a removed or unknown sheet, another workbook, a tainted name, a table on a removed
/// sheet, or a 3-D span with a removed sheet, or it could not be fully read; or it uses the spill
/// operator while a dynamic-array anchor on a kept sheet is frozen.
/// </param>
/// <param name="CallsIndirect">
/// It calls <c>INDIRECT</c> or another function whose result depends on the set of sheets,
/// directly or through a defined name.
/// </param>
/// <param name="CallsUserFunction">
/// The VBA project is removed and the formula calls a function Excel does not define, directly or
/// through a defined name; after the recalculation the extraction requests it would show #NAME?.
/// </param>
internal readonly record struct FormulaTaint(bool Tainted, bool CallsIndirect, bool CallsUserFunction = false)
{
    /// <summary>Gets a value indicating whether a cell formula with this taint is frozen.</summary>
    public bool Freezes => Tainted || CallsIndirect || CallsUserFunction;

    /// <summary>Combines two taints, as for a cell that shares another cell's formula.</summary>
    public FormulaTaint Or(FormulaTaint other) =>
        new(Tainted || other.Tainted, CallsIndirect || other.CallsIndirect, CallsUserFunction || other.CallsUserFunction);
}

/// <summary>
/// How far the relative coordinates of a formula move between the cells it applies to: the
/// smallest and largest row and column offset from the cell its text is written for.
/// </summary>
/// <remarks>
/// A cell formula is written for its own cell (<see cref="None"/>). A shared formula is written
/// for its defining cell and applies to the group's range, and a conditional format or a
/// validation to its range list. A relative coordinate shifted by both extremes bounds every cell
/// it reads in between, because shifting is linear.
/// </remarks>
internal sealed record ReferenceShift
{
    /// <exception cref="ArgumentException">A smallest offset is larger than its largest.</exception>
    public ReferenceShift(int minimumRow, int maximumRow, int minimumColumn, int maximumColumn)
    {
        if (minimumRow > maximumRow || minimumColumn > maximumColumn)
        {
            throw new ArgumentException("A smallest offset cannot be larger than the largest.");
        }

        MinimumRow = minimumRow;
        MaximumRow = maximumRow;
        MinimumColumn = minimumColumn;
        MaximumColumn = maximumColumn;
    }

    /// <summary>Gets the shift of a formula written for the one cell it is in.</summary>
    public static ReferenceShift None { get; } = new(0, 0, 0, 0);

    public int MinimumRow { get; }

    public int MaximumRow { get; }

    public int MinimumColumn { get; }

    public int MaximumColumn { get; }

    /// <summary>The shift of a formula written for <paramref name="anchor"/> that applies to every cell of <paramref name="cells"/>.</summary>
    public static ReferenceShift Over(CellArea cells, int anchorRow, int anchorColumn)
    {
        ArgumentNullException.ThrowIfNull(cells);
        return new(cells.FirstRow - anchorRow, cells.LastRow - anchorRow, cells.FirstColumn - anchorColumn, cells.LastColumn - anchorColumn);
    }

    /// <summary>
    /// The shift of a conditional format's or a validation's formulas over its range list. Which
    /// cell anchors a list of several areas is not confirmed, so both candidates count: the
    /// top-left cell of the first area and the top-left cell of the list's bounding box.
    /// </summary>
    public static ReferenceShift OverList(IReadOnlyList<CellArea> areas)
    {
        ArgumentNullException.ThrowIfNull(areas);
        CellArea hull = CellArea.Hull(areas);
        return Over(hull, areas[0].FirstRow, areas[0].FirstColumn).Union(Over(hull, hull.FirstRow, hull.FirstColumn));
    }

    /// <summary>The smallest shift that covers both.</summary>
    public ReferenceShift Union(ReferenceShift other)
    {
        ArgumentNullException.ThrowIfNull(other);
        return new(
            Math.Min(MinimumRow, other.MinimumRow),
            Math.Max(MaximumRow, other.MaximumRow),
            Math.Min(MinimumColumn, other.MinimumColumn),
            Math.Max(MaximumColumn, other.MaximumColumn));
    }
}

/// <summary>
/// The format-independent rules that decide which formulas still read only what the output keeps.
/// </summary>
/// <remarks>
/// <para>
/// Names match as Excel compares them: whole name, ordinal ignoring case. A defined name is
/// tainted when it is local to a removed sheet or its definition is tainted; taint spreads through
/// names that use tainted names until nothing changes, so cycles are harmless.
/// </para>
/// <para>
/// Name resolution follows Excel for cell formulas: an unqualified identifier on sheet S is S's
/// local name if one exists, else the workbook-level name, else a table. A workbook-level name's
/// definition has no sheet of its own, so there an identifier is tainted if any name it could mean
/// is tainted. An identifier that matches no name and no table reads nothing; Excel shows #NAME?.
/// </para>
/// <para>
/// A frozen dynamic-array anchor keeps its spilled values but no longer spills, so a spill
/// reference (<c>A1#</c>) to it would read #REF! on recalculation. Which anchor a spill reference
/// names is not tracked: when any anchor on a kept sheet freezes, every use of the spill operator
/// is tainted, the way every data table freezes when anything freezes.
/// </para>
/// <para>
/// Calls to functions Excel does not define matter only when the VBA project that may define them
/// is removed. Like INDIRECT they do not taint a defined name: the name stays, and every formula
/// that uses it freezes.
/// </para>
/// <para>
/// A kept sheet may be limited to a kept range (plans/extract-range.md). Then a reference taints
/// unless every cell it covers on a limited sheet is in that sheet's range, on its own sheet, on
/// another sheet, and on each sheet of a 3-D span; a reference to a kept sheet that is not limited
/// is always inside. While any sheet is limited, a function that can reach past its arguments
/// (<c>OFFSET</c>, <c>SUMIF</c>, and the rest of <see cref="ExcelFunctionNames.ReachingPastArguments"/>)
/// and a computed range operand taint too, since their extent is not written in the formula. A relative coordinate shifted past the
/// sheet edge taints. A defined name has no cell of its own, so a relative reference to a limited
/// sheet in it taints, and an unqualified or bare <c>!</c> reference taints while any sheet is
/// limited. Without a limited sheet none of these rules applies.
/// </para>
/// </remarks>
internal sealed class ExtractTaintModel
{
    private readonly Dictionary<string, int> sheetPositions = new(StringComparer.OrdinalIgnoreCase);
    private readonly bool[] removed;
    private readonly Dictionary<string, List<int>> namesByName = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> tables = new(StringComparer.OrdinalIgnoreCase);
    private readonly bool[] taintedNames;
    private readonly bool[] indirectNames;
    private readonly bool[] userFunctionNames;
    private readonly bool userFunctionsRemoved;
    private readonly CellArea?[] keptRanges;

    /// <param name="sheetNames">Every sheet of the workbook, in workbook order.</param>
    /// <param name="removedSheets">Positions of the sheets the output will not have.</param>
    /// <param name="names">Every defined name of the workbook.</param>
    /// <param name="tableInfos">Every table of the workbook.</param>
    /// <param name="spillAnchorsFrozen">
    /// Whether a dynamic-array anchor on a kept sheet is frozen, which taints every use of the
    /// spill operator.
    /// </param>
    /// <param name="userFunctionsRemoved">
    /// Whether the VBA project is removed, so a call to a function Excel does not define freezes.
    /// </param>
    /// <param name="keptRanges">The kept range of each limited sheet, by workbook position; none by default.</param>
    /// <exception cref="InvalidDataException">Two sheets share a name, or a position is out of range.</exception>
    public ExtractTaintModel(
        IReadOnlyList<string> sheetNames,
        IEnumerable<int> removedSheets,
        IReadOnlyList<DefinedNameInfo> names,
        IReadOnlyList<TableInfo> tableInfos,
        bool spillAnchorsFrozen = false,
        bool userFunctionsRemoved = false,
        IReadOnlyDictionary<int, CellArea>? keptRanges = null)
    {
        ArgumentNullException.ThrowIfNull(sheetNames);
        ArgumentNullException.ThrowIfNull(removedSheets);
        ArgumentNullException.ThrowIfNull(names);
        ArgumentNullException.ThrowIfNull(tableInfos);

        SheetNames = sheetNames;
        SpillAnchorsFrozen = spillAnchorsFrozen;
        this.userFunctionsRemoved = userFunctionsRemoved;
        for (int index = 0; index < sheetNames.Count; index++)
        {
            if (!sheetPositions.TryAdd(sheetNames[index], index))
            {
                throw new InvalidDataException($"The workbook has more than one sheet named '{sheetNames[index]}'.");
            }
        }

        removed = new bool[sheetNames.Count];
        foreach (int sheet in removedSheets)
        {
            removed[CheckSheet(sheet)] = true;
        }

        this.keptRanges = new CellArea?[sheetNames.Count];
        foreach ((int sheet, CellArea range) in keptRanges ?? new Dictionary<int, CellArea>())
        {
            if (removed[CheckSheet(sheet)])
            {
                throw new ArgumentException($"Sheet position {sheet} is removed, so it cannot be limited to a range.", nameof(keptRanges));
            }

            this.keptRanges[sheet] = range ?? throw new ArgumentException("A kept range cannot be null.", nameof(keptRanges));
            HasLimitedSheets = true;
        }

        Names = names;
        for (int index = 0; index < names.Count; index++)
        {
            if (names[index].LocalSheet is { } local)
            {
                CheckSheet(local);
            }

            if (!namesByName.TryGetValue(names[index].Name, out List<int>? sameName))
            {
                sameName = [];
                namesByName.Add(names[index].Name, sameName);
            }

            sameName.Add(index);
        }

        foreach (TableInfo table in tableInfos)
        {
            tables.TryAdd(table.Name, CheckSheet(table.Sheet));
        }

        taintedNames = new bool[names.Count];
        indirectNames = new bool[names.Count];
        userFunctionNames = new bool[names.Count];
        SpreadNameTaint();
    }

    /// <summary>Gets every sheet name in workbook order.</summary>
    public IReadOnlyList<string> SheetNames { get; }

    /// <summary>Gets every defined name.</summary>
    public IReadOnlyList<DefinedNameInfo> Names { get; }

    /// <summary>Gets a value indicating whether every use of the spill operator is tainted.</summary>
    public bool SpillAnchorsFrozen { get; }

    /// <summary>Gets a value indicating whether any kept sheet is limited to a range.</summary>
    public bool HasLimitedSheets { get; }

    /// <summary>Gets the kept range of the sheet at <paramref name="position"/>; null when the sheet is not limited.</summary>
    public CellArea? KeptRange(int position) => keptRanges[position];

    /// <summary>Gets a value indicating whether the defined name at <paramref name="index"/> is deleted.</summary>
    public bool IsNameTainted(int index) => taintedNames[index];

    /// <summary>Gets a value indicating whether the sheet at <paramref name="position"/> is removed.</summary>
    public bool IsRemoved(int position) => removed[position];

    /// <summary>
    /// Gets a value indicating whether a 3-D span of <paramref name="references"/> covers, by
    /// this model's sheet order, a sheet that <paramref name="other"/> does not have. A model of
    /// the output alone cannot see a removed middle sheet; the source's order can.
    /// </summary>
    public bool SpansSheetMissingFrom(FormulaReferences references, ExtractTaintModel other)
    {
        foreach (SheetSpan span in references.Sheets.Where(span => span.Last is not null))
        {
            int first = FindSheet(span.First) ?? -1;
            int last = FindSheet(span.Last!) ?? -1;
            for (int index = Math.Min(first, last); index <= Math.Max(first, last); index++)
            {
                if (index < 0 || other.FindSheet(SheetNames[index]) is null)
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>Finds a sheet's workbook position by name.</summary>
    public int? FindSheet(string name) =>
        sheetPositions.TryGetValue(name, out int position) ? position : null;

    /// <summary>
    /// What a pivot cache source given by name reads: a table, or the defined name Excel resolves
    /// in the scope of <paramref name="sheet"/> (the sheet of a local name, written beside it), or
    /// a workbook-level name without one. The sheet, when given, counts too.
    /// </summary>
    /// <returns>
    /// False, adding nothing, when the name resolves to nothing: the caller reports the source as
    /// unreadable, so a cache that would point at a missing name fails.
    /// </returns>
    public bool AddNamedSource(FormulaReferences.Builder references, string? sheet, string name)
    {
        ArgumentNullException.ThrowIfNull(references);
        ArgumentNullException.ThrowIfNull(name);
        NameReference reference = new(sheet, name);
        bool definedName = ResolveName(reference, contextSheet: null) is not null;
        if (!definedName && !tables.ContainsKey(name))
        {
            return false;
        }

        if (sheet is not null)
        {
            references.AddSheet(new SheetSpan(sheet, null));
        }

        if (definedName)
        {
            references.AddName(reference);
        }
        else
        {
            references.AddTable(name);
        }

        return true;
    }

    /// <summary>Finds the workbook position of the sheet that holds a table, by table name.</summary>
    public int? FindTable(string name) => tables.TryGetValue(name, out int sheet) ? sheet : null;

    /// <summary>Judges a formula located on <paramref name="contextSheet"/>.</summary>
    /// <param name="references">What the formula reads.</param>
    /// <param name="contextSheet">
    /// The sheet the formula is on, which local names resolve against; null for a workbook-level
    /// name's definition.
    /// </param>
    public FormulaTaint Classify(FormulaReferences references, int? contextSheet) =>
        Classify(references, contextSheet, ReferenceShift.None);

    /// <summary>Judges a formula located on <paramref name="contextSheet"/> whose relative coordinates move.</summary>
    /// <param name="references">What the formula reads.</param>
    /// <param name="contextSheet">The sheet the formula is on, which its unqualified references and local names mean.</param>
    /// <param name="shift">
    /// How far its relative coordinates move over the cells it applies to; null when that is not
    /// known, so a relative coordinate on a limited sheet taints.
    /// </param>
    public FormulaTaint Classify(FormulaReferences references, int? contextSheet, ReferenceShift? shift)
    {
        ArgumentNullException.ThrowIfNull(references);
        return Evaluate(references, contextSheet, shift, definedName: false);
    }

    /// <summary>
    /// Judges a defined name's definition by the same rules the model applies to the workbook's
    /// own names, for a name the model was not built with (the verifier's output-side check).
    /// </summary>
    /// <param name="references">What the definition reads.</param>
    /// <param name="localSheet">The sheet the name is local to; null for a workbook-level name.</param>
    public FormulaTaint ClassifyDefinedName(FormulaReferences references, int? localSheet)
    {
        ArgumentNullException.ThrowIfNull(references);
        return Evaluate(references, localSheet, shift: null, definedName: true);
    }

    /// <summary>
    /// Finds the defined name a reference means, as Excel resolves it on <paramref name="contextSheet"/>.
    /// </summary>
    /// <returns>The index into <see cref="Names"/>, or null when no defined name matches.</returns>
    public int? ResolveName(NameReference reference, int? contextSheet)
    {
        ArgumentNullException.ThrowIfNull(reference);
        if (!namesByName.TryGetValue(reference.Name, out List<int>? sameName))
        {
            return null;
        }

        int? scope = reference.WorkbookLevel ? null : reference.Sheet is { } qualifier ? FindSheet(qualifier) : contextSheet;
        if (reference.Sheet is not null && scope is null)
        {
            return null;
        }

        foreach (int index in sameName)
        {
            if (scope is not null && Names[index].LocalSheet == scope)
            {
                return index;
            }
        }

        foreach (int index in sameName)
        {
            if (Names[index].LocalSheet is null)
            {
                return index;
            }
        }

        return null;
    }

    private int CheckSheet(int position) =>
        position >= 0 && position < removed.Length
            ? position
            : throw new InvalidDataException($"Sheet position {position} does not exist.");

    private void SpreadNameTaint()
    {
        for (int index = 0; index < Names.Count; index++)
        {
            taintedNames[index] = Names[index].LocalSheet is { } local && removed[local];
        }

        bool changed = true;
        while (changed)
        {
            changed = false;
            for (int index = 0; index < Names.Count; index++)
            {
                if (taintedNames[index] && indirectNames[index] && userFunctionNames[index])
                {
                    continue;
                }

                FormulaTaint taint = Evaluate(Names[index].References, Names[index].LocalSheet, shift: null, definedName: true);
                if (taint.Tainted && !taintedNames[index])
                {
                    taintedNames[index] = true;
                    changed = true;
                }

                if (taint.CallsIndirect && !indirectNames[index])
                {
                    indirectNames[index] = true;
                    changed = true;
                }

                if (taint.CallsUserFunction && !userFunctionNames[index])
                {
                    userFunctionNames[index] = true;
                    changed = true;
                }
            }
        }
    }

    // A defined name's relative coordinates have no cell of their own (shift is null), and its
    // unqualified references mean whatever sheet it is used on.
    private FormulaTaint Evaluate(FormulaReferences references, int? contextSheet, ReferenceShift? shift, bool definedName)
    {
        bool tainted = references.IsUnreadable || references.ReadsExternalWorkbook || (SpillAnchorsFrozen && references.UsesSpill) ||
            (HasLimitedSheets && ReadsOutsideKeptRanges(references, definedName ? null : contextSheet, shift));
        bool indirect = references.CallsIndirect;
        bool userFunction = userFunctionsRemoved && references.CallsUserFunction;

        foreach (SheetSpan span in references.Sheets)
        {
            tainted |= SpanIsTainted(span);
        }

        foreach (NameReference name in references.Names)
        {
            (bool nameTainted, bool nameIndirect, bool nameUserFunction) = EvaluateName(name, contextSheet);
            tainted |= nameTainted;
            indirect |= nameIndirect;
            userFunction |= nameUserFunction;
        }

        foreach (int index in references.NameIndexes)
        {
            if (index < 0 || index >= Names.Count)
            {
                tainted = true;
                continue;
            }

            tainted |= taintedNames[index];
            indirect |= indirectNames[index];
            userFunction |= userFunctionNames[index];
        }

        foreach (string table in references.Tables)
        {
            tainted |= !tables.TryGetValue(table, out int sheet) || removed[sheet];
        }

        return new FormulaTaint(tainted, indirect, userFunction);
    }

    // Whether a reference may read a cell outside a limited sheet's kept range. A span that names
    // a missing or removed sheet is SpanIsTainted's, so it is passed over here.
    private bool ReadsOutsideKeptRanges(FormulaReferences references, int? unqualifiedSheet, ReferenceShift? shift)
    {
        if (references.ReachesPastArguments || references.UsesComputedRange)
        {
            return true;
        }

        foreach (AreaReference area in references.Areas)
        {
            if (area.Sheet is not { } span)
            {
                if (unqualifiedSheet is not int sheet || !IsInside(sheet, area, shift))
                {
                    return true;
                }

                continue;
            }

            if (FindSheet(span.First) is not int first || FindSheet(span.Last ?? span.First) is not int last)
            {
                continue;
            }

            for (int position = Math.Min(first, last); position <= Math.Max(first, last); position++)
            {
                if (!IsInside(position, area, shift))
                {
                    return true;
                }
            }
        }

        return false;
    }

    private bool IsInside(int sheet, AreaReference area, ReferenceShift? shift)
    {
        if (keptRanges[sheet] is not { } range)
        {
            return true;
        }

        if (shift is null && area.HasRelativeCoordinate)
        {
            return false;
        }

        ReferenceShift moves = shift ?? ReferenceShift.None;
        (int firstRow, int lastRow) = Bounds(area.First.Row, area.First.RowRelative, area.Last.Row, area.Last.RowRelative, moves.MinimumRow, moves.MaximumRow);
        (int firstColumn, int lastColumn) = Bounds(
            area.First.Column,
            area.First.ColumnRelative,
            area.Last.Column,
            area.Last.ColumnRelative,
            moves.MinimumColumn,
            moves.MaximumColumn);

        // Past the sheet edge Excel wraps the coordinate around, which this model does not follow.
        return firstRow >= 1 && lastRow <= CellArea.MaximumRow && firstColumn >= 1 && lastColumn <= CellArea.MaximumColumn &&
            range.Contains(new CellArea(firstRow, firstColumn, lastRow, lastColumn));
    }

    // The lowest and highest value two corner coordinates take over every shift; a fixed
    // coordinate does not move.
    private static (int First, int Last) Bounds(int first, bool firstRelative, int last, bool lastRelative, int minimum, int maximum)
    {
        int firstLow = firstRelative ? first + minimum : first;
        int firstHigh = firstRelative ? first + maximum : first;
        int lastLow = lastRelative ? last + minimum : last;
        int lastHigh = lastRelative ? last + maximum : last;
        return (Math.Min(firstLow, lastLow), Math.Max(firstHigh, lastHigh));
    }

    private bool SpanIsTainted(SheetSpan span)
    {
        if (FindSheet(span.First) is not int first)
        {
            return true;
        }

        if (span.Last is null)
        {
            return removed[first];
        }

        if (FindSheet(span.Last) is not int last)
        {
            return true;
        }

        // Removing any sheet between the two ends changes what the span covers.
        for (int position = Math.Min(first, last); position <= Math.Max(first, last); position++)
        {
            if (removed[position])
            {
                return true;
            }
        }

        return false;
    }

    private (bool Tainted, bool Indirect, bool UserFunction) EvaluateName(NameReference name, int? contextSheet)
    {
        if (name.Sheet is { } qualifier && (FindSheet(qualifier) is not int qualifierSheet || removed[qualifierSheet]))
        {
            return (true, false, false);
        }

        if (!namesByName.TryGetValue(name.Name, out List<int>? sameName))
        {
            return name.Sheet is null && tables.TryGetValue(name.Name, out int tableSheet)
                ? (removed[tableSheet], false, false)
                : (false, false, false);
        }

        // A workbook-level definition: any name this identifier could mean.
        if (name.Sheet is null && contextSheet is null && !name.WorkbookLevel)
        {
            return (
                sameName.Any(index => taintedNames[index]),
                sameName.Any(index => indirectNames[index]),
                sameName.Any(index => userFunctionNames[index]));
        }

        return ResolveName(name, contextSheet) is int resolved
            ? (taintedNames[resolved], indirectNames[resolved], userFunctionNames[resolved])
            : (false, false, false);
    }
}
