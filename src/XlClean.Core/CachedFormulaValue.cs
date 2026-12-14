namespace XlClean.Core;

/// <summary>
/// The rule every operation uses before it replaces an OpenXML formula cell by its saved value:
/// the formula element goes and the cell keeps everything else, which is only safe when the cell
/// holds a cached result.
/// </summary>
internal static class CachedFormulaValue
{
    /// <summary>
    /// Warning for a workbook in manual calculation mode. The desktop app recognizes it by the
    /// phrase "manual calculation", so keep that phrase.
    /// </summary>
    public const string ManualCalculationWarning =
        "The workbook uses manual calculation; cached formula values may be out of date.";

    /// <summary>
    /// A formula cell has a cached result when it has a value element, and that value is not
    /// empty unless the result is text.
    /// </summary>
    /// <param name="valueText">The text of the cell's <c>v</c> element, or null when it has none.</param>
    /// <param name="isTextResult">Whether the cell's type is <c>str</c>, a formula's text result.</param>
    /// <remarks>
    /// Writers such as openpyxl emit an empty <c>&lt;v&gt;&lt;/v&gt;</c> for formulas they never
    /// calculated. For a number, boolean, or error cell that is no result at all, and keeping it
    /// would silently blank the cell. Excel saves a formula that returns "" as <c>t="str"</c> with
    /// an empty value, which is a real result.
    /// </remarks>
    public static bool IsPresent(string? valueText, bool isTextResult) =>
        valueText is not null && (valueText.Length > 0 || isTextResult);

    /// <summary>The file-level failure for a formula to replace that has no cached result.</summary>
    public static WorkbookFailureException Missing(string sheetName, string cellReference) =>
        new MissingCachedValueException(sheetName, cellReference);

    private sealed class MissingCachedValueException(string sheetName, string cellReference)
        : WorkbookFailureException(
            WorkbookFailureKind.MissingCachedValue,
            $"Worksheet '{sheetName}', cell '{cellReference}' has a formula but no cached value. " +
            "Open and recalculate the workbook in Excel, save it, and try again.");
}
