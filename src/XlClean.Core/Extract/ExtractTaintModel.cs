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
    /// <exception cref="InvalidDataException">Two sheets share a name, or a position is out of range.</exception>
    public ExtractTaintModel(
        IReadOnlyList<string> sheetNames,
        IEnumerable<int> removedSheets,
        IReadOnlyList<DefinedNameInfo> names,
        IReadOnlyList<TableInfo> tableInfos,
        bool spillAnchorsFrozen = false,
        bool userFunctionsRemoved = false)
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

    /// <summary>Gets a value indicating whether a defined name or table has this name.</summary>
    public bool HasNameOrTable(string name) => namesByName.ContainsKey(name) || tables.ContainsKey(name);

    /// <summary>Finds the workbook position of the sheet that holds a table, by table name.</summary>
    public int? FindTable(string name) => tables.TryGetValue(name, out int sheet) ? sheet : null;

    /// <summary>Judges a formula located on <paramref name="contextSheet"/>.</summary>
    /// <param name="references">What the formula reads.</param>
    /// <param name="contextSheet">
    /// The sheet the formula is on, which local names resolve against; null for a workbook-level
    /// name's definition.
    /// </param>
    public FormulaTaint Classify(FormulaReferences references, int? contextSheet)
    {
        ArgumentNullException.ThrowIfNull(references);
        return Evaluate(references, contextSheet);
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

                FormulaTaint taint = Evaluate(Names[index].References, Names[index].LocalSheet);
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

    private FormulaTaint Evaluate(FormulaReferences references, int? contextSheet)
    {
        bool tainted = references.IsUnreadable || references.ReadsExternalWorkbook || (SpillAnchorsFrozen && references.UsesSpill);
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
