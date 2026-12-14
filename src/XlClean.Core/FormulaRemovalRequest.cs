namespace XlClean.Core;

using System.Diagnostics.CodeAnalysis;
using System.Globalization;

/// <summary>
/// Describes one immutable batch of workbook conversions.
/// </summary>
public sealed class FormulaRemovalRequest
{
    /// <summary>
    /// The largest row number supported by the Excel worksheet format.
    /// </summary>
    public const int MaximumRowNumber = 1_048_576;

    /// <summary>
    /// Initializes a new formula-removal request.
    /// </summary>
    /// <param name="inputPaths">Workbook paths to process in order.</param>
    /// <param name="outputDirectory">Directory in which outputs are created.</param>
    /// <param name="startRow">First worksheet row whose cell formulas are converted.</param>
    /// <param name="excludedSheetNamePatterns">
    /// Case-insensitive substrings identifying sheets that remain unchanged.
    /// </param>
    /// <exception cref="ArgumentException">
    /// An input path is blank, the input sequence is empty, or the output directory is invalid.
    /// </exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="startRow"/> is outside the Excel worksheet range.
    /// </exception>
    public FormulaRemovalRequest(
        IEnumerable<string> inputPaths,
        string outputDirectory,
        int startRow = 1,
        IEnumerable<string>? excludedSheetNamePatterns = null)
    {
        ArgumentNullException.ThrowIfNull(inputPaths);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);

        string[] inputs = inputPaths.ToArray();
        if (inputs.Length == 0)
        {
            throw new ArgumentException("At least one input workbook is required.", nameof(inputPaths));
        }

        if (inputs.Any(string.IsNullOrWhiteSpace))
        {
            throw new ArgumentException("Input workbook paths cannot be blank.", nameof(inputPaths));
        }

        if (startRow is < 1 or > MaximumRowNumber)
        {
            throw new ArgumentOutOfRangeException(
                nameof(startRow),
                startRow,
                $"The start row must be between 1 and {MaximumRowNumber:N0}.");
        }

        InputPaths = Array.AsReadOnly(inputs);
        OutputDirectory = Path.GetFullPath(outputDirectory);
        Options = FormulaRemovalOptions.Create(startRow, excludedSheetNamePatterns ?? []);
    }

    /// <summary>
    /// Gets the workbook paths to process in order.
    /// </summary>
    public IReadOnlyList<string> InputPaths { get; }

    /// <summary>
    /// Gets the destination directory.
    /// </summary>
    public string OutputDirectory { get; }

    /// <summary>
    /// Gets the first row whose cell formulas are converted.
    /// </summary>
    public int StartRow => Options.StartRow;

    /// <summary>
    /// Gets the case-insensitive sheet-name substrings that remain unchanged.
    /// </summary>
    public IReadOnlyList<string> ExcludedSheetNamePatterns => Options.ExcludedSheetNamePatterns;

    /// <summary>Gets the part of the request that applies to each workbook.</summary>
    internal FormulaRemovalOptions Options { get; }

    /// <summary>Reads a start row written as plain digits, as the command line and a profile take it.</summary>
    /// <param name="text">The row as written.</param>
    /// <param name="startRow">The row; 0 when the text is not one.</param>
    /// <param name="error">What is wrong with the text; null when it is a row.</param>
    public static bool TryParseStartRow(string text, out int startRow, [NotNullWhen(false)] out string? error)
    {
        if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out startRow) &&
            startRow is >= 1 and <= MaximumRowNumber)
        {
            error = null;
            return true;
        }

        startRow = 0;
        error = $"Start row must be an integer from 1 to {MaximumRowNumber}.";
        return false;
    }
}

/// <summary>What formula removal does to one workbook, whatever batch or chain it runs in.</summary>
internal sealed record FormulaRemovalOptions(int StartRow, IReadOnlyList<string> ExcludedSheetNamePatterns)
{
    /// <summary>Trims the patterns and drops blank and repeated ones.</summary>
    public static FormulaRemovalOptions Create(int startRow, IEnumerable<string> excludedSheetNamePatterns) =>
        new(
            startRow,
            Array.AsReadOnly(excludedSheetNamePatterns
                .Select(pattern => pattern?.Trim())
                .OfType<string>()
                .Where(pattern => pattern.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray()));
}
