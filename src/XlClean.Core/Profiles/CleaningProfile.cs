namespace XlClean.Core.Profiles;

using System.Text;
using XlClean.Core.Extract;

/// <summary>
/// A named set of cleaning rules from a workbook's rule sheet: sheet extraction always runs, then
/// formula removal and style cleanup when the profile turns them on.
/// </summary>
/// <param name="Name">The name as its first row writes it; names compare ignoring case.</param>
/// <param name="Extract">How the profile extracts.</param>
/// <param name="Values">How the profile removes formulas; null when it does not.</param>
/// <param name="CleansStyles">Whether the profile cleans styles, a step without options.</param>
public sealed record CleaningProfile(string Name, ProfileExtractRules Extract, ProfileValuesRules? Values, bool CleansStyles)
{
    /// <summary>The rule <see cref="IsValidName"/> applies, for a message that quotes the name before it.</summary>
    public const string NameRule = "may hold only letters, digits, '-', and '_'";

    /// <summary>
    /// Gets a value indicating whether a profile can have this name. The name becomes part of the
    /// output file name, so only letters of any script, digits, '-', and '_' are allowed. A
    /// combining mark is not a letter, since a name could then be written in two ways.
    /// </summary>
    public static bool IsValidName(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return name.Length > 0 && name.EnumerateRunes().All(rune => Rune.IsLetterOrDigit(rune) || rune.Value is '-' or '_');
    }
}

/// <summary>What a profile keeps.</summary>
/// <param name="Sheets">The worksheets to keep whole, as written.</param>
/// <param name="Ranges">
/// The worksheets to keep in part. With no sheet here or in <paramref name="Sheets"/>, every sheet
/// but the rule sheet is kept.
/// </param>
/// <param name="KeepVbaProject">Whether the VBA project is kept instead of removed.</param>
public sealed record ProfileExtractRules(IReadOnlyList<string> Sheets, IReadOnlyList<SheetRange> Ranges, bool KeepVbaProject);

/// <summary>Where a profile replaces formulas by their saved values.</summary>
/// <param name="StartRow">The first row converted.</param>
/// <param name="ExcludedSheetNamePatterns">Case-insensitive substrings of the sheets left unchanged.</param>
public sealed record ProfileValuesRules(int StartRow, IReadOnlyList<string> ExcludedSheetNamePatterns);
