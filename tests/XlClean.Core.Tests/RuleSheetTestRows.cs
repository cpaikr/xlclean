namespace XlClean.Core.Tests;

using System.Globalization;
using XlClean.Core.Profiles;

/// <summary>Rule sheets written as one line for each row, with its cells joined by '|'.</summary>
internal static class RuleSheetTestRows
{
    public const string Marker = "xlclean|1";
    public const string Headers = "profile|step|option|value";

    /// <summary>The rows of a sheet from row 1, as the reader hands them to the parser.</summary>
    public static IReadOnlyList<RuleRow> Rows(params string[] lines) =>
        [.. lines
            .Select((line, index) => new RuleRow(index + 1, Cells(line)))
            .Where(row => row.Cells.Any(cell => cell is not null))];

    /// <summary>The marker, the headers, and then <paramref name="rules"/> from row 3.</summary>
    public static IReadOnlyList<RuleRow> RuleRows(params string[] rules) => Rows([Marker, Headers, .. rules]);

    /// <summary>The sheetData of a rule sheet whose rules start in row 3, for <see cref="ExtractTestWorkbook"/>.</summary>
    public static string SheetData(params string[] rules) =>
        string.Concat(Rows([Marker, Headers, .. rules]).Select(row =>
            $"""<row r="{row.Number}">{string.Concat(row.Cells.Select((cell, column) => cell is null ? string.Empty : Cell(column, row.Number, cell)))}</row>"""));

    private static string Cell(int column, int row, string text) =>
        $"""<c r="{(char)('A' + column)}{row.ToString(CultureInfo.InvariantCulture)}" t="inlineStr"><is><t xml:space="preserve">{ExtractTestWorkbook.Escape(text)}</t></is></c>""";

    private static string?[] Cells(string line)
    {
        string[] written = line.Split('|');
        return [.. Enumerable.Range(0, RuleSheetParser.ColumnCount).Select(column =>
            column < written.Length && written[column].Length > 0 ? written[column] : null)];
    }
}
