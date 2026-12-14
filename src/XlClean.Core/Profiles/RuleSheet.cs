namespace XlClean.Core.Profiles;

using XlClean.Core.Extract;

/// <summary>The worksheet in which a workbook carries its own cleaning rules (plans/profiles.md).</summary>
public static class RuleSheet
{
    /// <summary>The sheet's name, compared as Excel compares names.</summary>
    public const string Name = "_xlclean";

    /// <summary>
    /// Phrase in the warning for an output that still holds the rule sheet. Keep it stable; a
    /// front end may recognize it.
    /// </summary>
    public const string KeptWarningPhrase = "still contains the _xlclean rule sheet";

    internal const string KeptWarning = $"The output {KeptWarningPhrase}; 'xlclean run' publishes a workbook without it.";

    internal static bool IsNamed(string sheetName) => string.Equals(sheetName, Name, StringComparison.OrdinalIgnoreCase);

    internal static bool IsIn(IEnumerable<string> sheetNames) => sheetNames.Any(IsNamed);
}

/// <summary>The rule sheet does not hold what this tool reads, or not the profile asked for.</summary>
internal sealed class RuleSheetException(string message)
    : WorkbookFailureException(WorkbookFailureKind.InvalidInput, message)
{
    public static RuleSheetException AtCell(int row, int column, string problem) =>
        new($"Cell {CellArea.ColumnName(column)}{row} of the '{RuleSheet.Name}' sheet {problem}");

    public static RuleSheetException AtRow(int row, string problem) =>
        new($"Row {row} of the '{RuleSheet.Name}' sheet: {problem}");
}
