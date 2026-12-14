namespace XlClean.Core;

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Opening rules shared by every operation that reads or rewrites an OpenXML workbook.
/// </summary>
internal static class OpenXmlWorkbook
{
    // The SDK's default part-size cap rejects large but legitimate worksheets.
    private const long MaximumCharactersInPart = 1_073_741_824;

    public static OpenSettings CreateOpenSettings() =>
        new()
        {
            AutoSave = false,
            MaxCharactersInPart = MaximumCharactersInPart,
        };

    /// <summary>Reopens a transformed package read-only and requires a readable sheets collection.</summary>
    /// <returns>The sheet names, in workbook order.</returns>
    public static IReadOnlyList<string> VerifyCanReopen(string workbookPath)
    {
        using SpreadsheetDocument document = SpreadsheetDocument.Open(
            workbookPath,
            false,
            CreateOpenSettings());

        Sheets sheets = document.WorkbookPart?.Workbook?.Sheets ??
            throw new InvalidDataException("The converted package has no readable sheets collection.");
        return [.. sheets.Elements<Sheet>().Select(sheet => sheet.Name?.Value).OfType<string>()];
    }

    /// <summary>
    /// Runs a step that reads a package through System.IO.Packaging, which reports a malformed
    /// relationship target, such as one PackUriHelper.ResolvePartUri cannot resolve, as an
    /// <see cref="ArgumentException"/>. The pipeline would report that as invalid input, but it
    /// describes the workbook, as the pipeline already treats it for .xlsb.
    /// </summary>
    public static T DescribingMalformedPackage<T>(Func<T> step)
    {
        ArgumentNullException.ThrowIfNull(step);
        try
        {
            return step();
        }
        catch (ArgumentException exception)
        {
            throw new InvalidDataException($"The workbook package is malformed: {exception.Message}", exception);
        }
    }
}
