namespace XlClean.Core.Extract;

/// <summary>What a workbook sheet entry holds.</summary>
internal enum WorkbookSheetKind
{
    /// <summary>A grid of cells; the only kind that can be kept.</summary>
    Worksheet,

    /// <summary>A sheet that holds one chart.</summary>
    ChartSheet,

    /// <summary>An Excel 5 dialog sheet.</summary>
    DialogSheet,

    /// <summary>An Excel 4.0 macro sheet.</summary>
    MacroSheet,

    /// <summary>A sheet whose relationship type this tool does not know.</summary>
    Other,
}

/// <summary>One entry of the workbook's sheet list, in workbook order.</summary>
internal sealed record WorkbookSheet(string Name, WorkbookSheetKind Kind, bool Visible);

/// <summary>Which sheets of a workbook are kept and which are removed, by workbook position.</summary>
/// <param name="Kept">Positions of the kept sheets, in workbook order.</param>
/// <param name="Removed">Positions of every other sheet, in workbook order.</param>
/// <param name="KeptRanges">The kept range of each limited sheet, by position; every key is a kept sheet.</param>
internal sealed record SheetSelection(IReadOnlyList<int> Kept, IReadOnlyList<int> Removed, IReadOnlyDictionary<int, CellArea> KeptRanges)
{
    /// <summary>Matches requested names against the workbook's sheets as Excel compares names.</summary>
    /// <param name="sheets">Every sheet of the workbook, in workbook order.</param>
    /// <param name="requestedNames">Every sheet to keep.</param>
    /// <param name="keptRanges">
    /// The kept range of each limited sheet, by requested name; every name must also be in
    /// <paramref name="requestedNames"/>, as <see cref="SheetExtractionRequest"/> ensures.
    /// </param>
    /// <exception cref="ExtractFailureException">
    /// A requested name is missing (invalid input), names a sheet that is not a worksheet
    /// (unsupported content), or every kept sheet is hidden (invalid input).
    /// </exception>
    /// <exception cref="InvalidDataException">Two workbook sheets share a name.</exception>
    public static SheetSelection Choose(
        IReadOnlyList<WorkbookSheet> sheets,
        IReadOnlyList<string> requestedNames,
        IReadOnlyDictionary<string, CellArea>? keptRanges = null)
    {
        ArgumentNullException.ThrowIfNull(sheets);
        ArgumentNullException.ThrowIfNull(requestedNames);

        Dictionary<string, int> positions = new(StringComparer.OrdinalIgnoreCase);
        for (int index = 0; index < sheets.Count; index++)
        {
            if (!positions.TryAdd(sheets[index].Name, index))
            {
                throw new InvalidDataException($"The workbook has more than one sheet named '{sheets[index].Name}'.");
            }
        }

        string[] missing = [.. requestedNames.Where(name => !positions.ContainsKey(name))];
        if (missing.Length > 0)
        {
            throw ExtractFailureException.InvalidInput(
                $"The workbook has no sheet named {string.Join(", ", missing.Select(name => $"'{name}'"))}.");
        }

        HashSet<int> kept = [.. requestedNames.Select(name => positions[name])];
        foreach (int index in kept.Order())
        {
            WorkbookSheet sheet = sheets[index];
            if (sheet.Kind != WorkbookSheetKind.Worksheet)
            {
                throw ExtractFailureException.Unsupported(
                    $"Sheet '{sheet.Name}' is {Describe(sheet.Kind)}; only worksheets can be kept.");
            }
        }

        if (!kept.Any(index => sheets[index].Visible))
        {
            throw ExtractFailureException.InvalidInput(
                "Every sheet to keep is hidden. Keep at least one visible sheet; Excel cannot open a workbook without one.");
        }

        Dictionary<int, CellArea> ranges = [];
        foreach ((string name, CellArea range) in keptRanges ?? new Dictionary<string, CellArea>())
        {
            if (!positions.TryGetValue(name, out int position) || !kept.Contains(position) || !ranges.TryAdd(position, range))
            {
                throw new ArgumentException($"The range for sheet '{name}' does not name exactly one kept sheet.", nameof(keptRanges));
            }
        }

        return new SheetSelection(
            Array.AsReadOnly([.. Enumerable.Range(0, sheets.Count).Where(kept.Contains)]),
            Array.AsReadOnly([.. Enumerable.Range(0, sheets.Count).Where(index => !kept.Contains(index))]),
            ranges.AsReadOnly());
    }

    private static string Describe(WorkbookSheetKind kind) =>
        kind switch
        {
            WorkbookSheetKind.ChartSheet => "a chart sheet",
            WorkbookSheetKind.DialogSheet => "a dialog sheet",
            WorkbookSheetKind.MacroSheet => "a macro sheet",
            _ => "not a worksheet",
        };
}
