namespace XlClean.Core.Profiles;

using XlClean.Core.Extract;

/// <summary>A row of the rule sheet with at least one filled cell in its rule columns.</summary>
/// <param name="Number">The one-based row number.</param>
/// <param name="Cells">The text of columns A to D; null where a cell is blank.</param>
internal sealed record RuleRow(int Number, IReadOnlyList<string?> Cells);

/// <summary>Turns the rows of a rule sheet into profiles, or fails on the first one it does not recognize.</summary>
/// <remarks>
/// The whole sheet is checked whatever profile is wanted, so a mistake never waits for the day its
/// profile runs. An option's value is read by the code that reads the command-line option of the
/// same name.
/// </remarks>
internal static class RuleSheetParser
{
    /// <summary>Rules are read from columns A to D; later columns hold notes.</summary>
    public const int ColumnCount = 4;

    private const string Marker = "xlclean";
    private const string SchemaVersion = "1";
    private const string KnownSteps = "use extract, values, or styles";

    private static readonly string[] Headers = ["profile", "step", "option", "value"];

    /// <summary>Reads every profile, in the order of their first rows.</summary>
    /// <param name="rows">The filled rows, in sheet order.</param>
    /// <exception cref="RuleSheetException">The sheet holds something this tool does not recognize.</exception>
    public static IReadOnlyList<CleaningProfile> Parse(IReadOnlyList<RuleRow> rows)
    {
        ArgumentNullException.ThrowIfNull(rows);
        CheckMarker(rows.FirstOrDefault(row => row.Number == 1));
        CheckHeaders(rows.FirstOrDefault(row => row.Number == 2));

        List<Builder> profiles = [];
        foreach (RuleRow row in rows.Where(row => row.Number > 2))
        {
            string name = Keyword(row, 0) ?? throw RuleSheetException.AtRow(row.Number, "the profile name is blank.");
            if (!CleaningProfile.IsValidName(name))
            {
                throw RuleSheetException.AtRow(row.Number, $"profile name '{name}' {CleaningProfile.NameRule}.");
            }

            Builder? profile = profiles.Find(candidate => string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase));
            if (profile is null)
            {
                profile = new Builder(name);
                profiles.Add(profile);
            }

            if (profile.Add(Keyword(row, 1), Keyword(row, 2), row.Cells[3]) is { } problem)
            {
                throw RuleSheetException.AtRow(row.Number, problem);
            }
        }

        return Array.AsReadOnly([.. profiles.Select(profile => profile.Build())]);
    }

    private static void CheckMarker(RuleRow? row)
    {
        if (!Holds(row, 0, Marker))
        {
            throw RuleSheetException.AtCell(1, 1, $"must hold '{Marker}'.");
        }

        if (!Holds(row, 1, SchemaVersion))
        {
            throw RuleSheetException.AtCell(1, 2, $"must hold the schema version this xlclean reads, {SchemaVersion}.");
        }

        for (int column = 2; column < ColumnCount; column++)
        {
            if (row!.Cells[column] is not null)
            {
                throw RuleSheetException.AtCell(1, column + 1, "must be blank; write notes from column E on.");
            }
        }
    }

    private static void CheckHeaders(RuleRow? row)
    {
        for (int column = 0; column < ColumnCount; column++)
        {
            if (!Holds(row, column, Headers[column]))
            {
                throw RuleSheetException.AtCell(2, column + 1, $"must hold the header '{Headers[column]}'.");
            }
        }
    }

    private static bool Holds(RuleRow? row, int column, string expected) =>
        row is not null && string.Equals(Keyword(row, column), expected, StringComparison.OrdinalIgnoreCase);

    private static string? Keyword(RuleRow row, int column) => row.Cells[column]?.Trim();

    /// <summary>Collects the rows of one profile. Each Add method returns what is wrong with a row, or null.</summary>
    private sealed class Builder(string name)
    {
        private readonly HashSet<string> keptSheets = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<string> sheets = [];
        private readonly List<SheetRange> ranges = [];
        private readonly List<string> excludedPatterns = [];
        private bool keepVbaProject;
        private bool removesFormulas;
        private bool cleansStyles;
        private int? startRow;

        public string Name => name;

        public string? Add(string? step, string? option, string? value)
        {
            if (option is null && value is not null)
            {
                return $"value '{value}' has no option beside it.";
            }

            switch (step?.ToLowerInvariant())
            {
                case null:
                    return $"the step is blank; {KnownSteps}.";
                case "extract":
                    return option is null ? null : AddExtractOption(option, value);
                case "values":
                    removesFormulas = true;
                    return option is null ? null : AddValuesOption(option, value);
                case "styles":
                    cleansStyles = true;
                    return option is null ? null : $"step 'styles' takes no option, but has '{option}'.";
                default:
                    return $"unknown step '{step}'; {KnownSteps}.";
            }
        }

        public CleaningProfile Build() =>
            new(
                name,
                new ProfileExtractRules(sheets.AsReadOnly(), ranges.AsReadOnly(), keepVbaProject),
                removesFormulas ? new ProfileValuesRules(startRow ?? 1, excludedPatterns.AsReadOnly()) : null,
                cleansStyles);

        private string? AddExtractOption(string option, string? value)
        {
            string known = option.ToLowerInvariant();
            if (known is not ("sheet" or "range" or "keep-vba"))
            {
                return $"unknown option '{option}' for step 'extract'; use sheet, range, or keep-vba.";
            }

            if (value is null)
            {
                return NeedsValue(option);
            }

            switch (known)
            {
                case "sheet":
                    sheets.Add(value);
                    return KeepSheet(value);

                case "range":
                    if (!SheetRange.TryParse(value, out SheetRange? range, out string? error))
                    {
                        return error;
                    }

                    ranges.Add(range);
                    return KeepSheet(range.Sheet);

                default:
                    if (value != "yes")
                    {
                        return $"option 'keep-vba' takes only the value 'yes', not '{value}'.";
                    }

                    if (keepVbaProject)
                    {
                        return Repeated(option);
                    }

                    keepVbaProject = true;
                    return null;
            }
        }

        private string? AddValuesOption(string option, string? value)
        {
            string known = option.ToLowerInvariant();
            if (known is not ("start-row" or "exclude"))
            {
                return $"unknown option '{option}' for step 'values'; use start-row or exclude.";
            }

            if (value is null)
            {
                return NeedsValue(option);
            }

            if (known == "exclude")
            {
                excludedPatterns.Add(value);
                return null;
            }

            if (startRow is not null)
            {
                return Repeated(option);
            }

            if (!FormulaRemovalRequest.TryParseStartRow(value, out int row, out string? error))
            {
                return error;
            }

            startRow = row;
            return null;
        }

        private string? KeepSheet(string sheet) =>
            RuleSheet.IsNamed(sheet)
                ? $"sheet '{sheet}' holds the rules, and every profile removes it."
                : keptSheets.Add(sheet)
                    ? null
                    : SheetExtractionRequest.DuplicateSheetMessage(sheet);

        private string Repeated(string option) => $"profile '{name}' gives option '{option}' more than once.";

        private static string NeedsValue(string option) => $"option '{option}' needs a value.";
    }
}
