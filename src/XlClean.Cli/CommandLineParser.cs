namespace XlClean.Cli;

using System.Diagnostics;
using XlClean.Core;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;

internal static class CommandLineParser
{
    private const string KeepVbaOption = "--keep-vba";
    private const string KeepMetadataOption = "--keep-metadata";

    // The commands each option applies to. Short forms are listed beside their long form because a
    // message quotes the option as typed.
    private static readonly Dictionary<string, CliCommand[]> OptionCommands = new(StringComparer.Ordinal)
    {
        ["-o"] = [CliCommand.Values, CliCommand.Styles, CliCommand.Extract, CliCommand.Run],
        ["--output"] = [CliCommand.Values, CliCommand.Styles, CliCommand.Extract, CliCommand.Run],
        ["-r"] = [CliCommand.Values],
        ["--start-row"] = [CliCommand.Values],
        ["-x"] = [CliCommand.Values],
        ["--exclude"] = [CliCommand.Values],
        ["-s"] = [CliCommand.Extract],
        ["--sheet"] = [CliCommand.Extract],
        ["--range"] = [CliCommand.Extract],
        [KeepVbaOption] = [CliCommand.Extract],
        [KeepMetadataOption] = [CliCommand.Run],
        ["--profile"] = [CliCommand.Run],
    };

    private static readonly Dictionary<string, CliCommand> Commands =
        Enum.GetValues<CliCommand>().ToDictionary(NameOf, StringComparer.Ordinal);

    /// <summary>The command name as typed and as reported in the JSON result.</summary>
    public static string NameOf(CliCommand command) =>
        command switch
        {
            CliCommand.Values => "values",
            CliCommand.Styles => "styles",
            CliCommand.Extract => "extract",
            CliCommand.Run => "run",
            CliCommand.Profiles => "profiles",
            CliCommand.Upgrade => "upgrade",
            _ => throw new ArgumentOutOfRangeException(nameof(command), command, null),
        };

    public static CommandLineParseResult Parse(IReadOnlyList<string> arguments)
    {
        ArgumentNullException.ThrowIfNull(arguments);

        // A bare invocation is the root help, so there is one command inventory.
        if (arguments.Count == 0)
        {
            return CommandLineParseResult.Help(null);
        }

        if (!Commands.TryGetValue(arguments[0], out CliCommand command))
        {
            return ParseRoot(arguments);
        }

        IReadOnlyList<string> commandArguments = [.. arguments.Skip(1)];
        CommandLineParseResult? discovery = ParseDiscovery(commandArguments, command);
        return discovery ?? (command == CliCommand.Upgrade
            ? ParseUpgrade(commandArguments)
            : ParseCommand(command, commandArguments));
    }

    // Without a command only discovery works. An option first is the 3.x
    // flat form, so the error names the command that replaced it.
    private static CommandLineParseResult ParseRoot(IReadOnlyList<string> arguments)
    {
        CommandLineParseResult? discovery = ParseDiscovery(arguments, null);
        if (discovery is not null)
        {
            return discovery;
        }

        string first = arguments[0];
        if (first == "--")
        {
            return CommandLineParseResult.Failure(
                "A command is required; for example 'xlclean values --output <directory> <workbook>...'.",
                null);
        }

        return first.StartsWith('-')
            ? CommandLineParseResult.Failure(
                $"A command is required before options; for example 'xlclean values {first} ...'.",
                null)
            : CommandLineParseResult.Failure($"Unknown command '{first}'.", null);
    }

    // Help wins over version, and both win over malformed arguments, so
    // discovery never depends on the rest of the command line being valid.
    private static CommandLineParseResult? ParseDiscovery(
        IReadOnlyList<string> arguments,
        CliCommand? command)
    {
        bool versionRequested = false;
        foreach (string argument in arguments)
        {
            if (argument == "--")
            {
                break;
            }

            if (argument is "--help" or "-h")
            {
                return CommandLineParseResult.Help(command);
            }

            versionRequested |= argument == "--version";
        }

        return versionRequested ? CommandLineParseResult.Version() : null;
    }

    // Upgrade takes only --check; it reads no workbooks.
    private static CommandLineParseResult ParseUpgrade(IReadOnlyList<string> arguments)
    {
        bool checkOnly = false;
        bool optionsEnded = false;
        foreach (string argument in arguments)
        {
            if (!optionsEnded && argument == "--")
            {
                optionsEnded = true;
            }
            else if (!optionsEnded && argument == "--check")
            {
                if (checkOnly)
                {
                    return CommandLineParseResult.Failure(CliCommand.Upgrade, "Option '--check' was provided more than once.");
                }

                checkOnly = true;
            }
            else if (!optionsEnded && argument.StartsWith('-'))
            {
                return CommandLineParseResult.Failure(CliCommand.Upgrade, $"Unknown option '{argument}'.");
            }
            else
            {
                return CommandLineParseResult.Failure(CliCommand.Upgrade, "'xlclean upgrade' takes no workbooks.");
            }
        }

        return CommandLineParseResult.Upgrade(checkOnly);
    }

    private static CommandLineParseResult ParseCommand(CliCommand command, IReadOnlyList<string> arguments)
    {
        OptionValues values = new();
        List<string> inputPaths = [];
        bool optionsEnded = false;

        for (int index = 0; index < arguments.Count; index++)
        {
            string argument = arguments[index];
            if (!optionsEnded && argument == "--")
            {
                optionsEnded = true;
                continue;
            }

            if (optionsEnded || !argument.StartsWith('-'))
            {
                inputPaths.Add(argument);
                continue;
            }

            (string option, string? inlineValue) = SplitOption(argument);
            if (ParseOption(command, option, inlineValue, arguments, ref index, values) is { } error)
            {
                return CommandLineParseResult.Failure(command, error);
            }
        }

        if (OptionCommands["--profile"].Contains(command) && values.ProfileName is null)
        {
            return CommandLineParseResult.Failure(command, "Required option '--profile' was not provided.");
        }

        if (OptionCommands["--output"].Contains(command) && values.OutputDirectory is null)
        {
            return CommandLineParseResult.Failure(command, "Required option '--output' was not provided.");
        }

        if (OptionCommands["--sheet"].Contains(command) && values.SheetNames.Count == 0)
        {
            return CommandLineParseResult.Failure(command, "At least one '--sheet' or '--range' option is required.");
        }

        if (inputPaths.Count == 0)
        {
            return CommandLineParseResult.Failure(command, "At least one input workbook is required.");
        }

        return CommandLineParseResult.Success(command, new CommandLineOptions(
            inputPaths.AsReadOnly(),
            values.OutputDirectory,
            values.StartRow ?? 1,
            values.ExcludedPatterns.AsReadOnly(),
            values.SheetNames.AsReadOnly(),
            values.KeptRanges.AsReadOnly(),
            values.KeepVbaProject,
            values.KeepMetadata,
            values.ProfileName));
    }

    /// <summary>Reads one option and its value into <paramref name="values"/>.</summary>
    /// <returns>What is wrong with it; null when nothing is.</returns>
    private static string? ParseOption(
        CliCommand command,
        string option,
        string? inlineValue,
        IReadOnlyList<string> arguments,
        ref int index,
        OptionValues values)
    {
        if (!OptionCommands.TryGetValue(option, out CliCommand[]? commands))
        {
            return $"Unknown option '{option}'.";
        }

        if (!commands.Contains(command))
        {
            return commands.Length == 1
                ? $"Option '{option}' applies only to 'xlclean {NameOf(commands[0])}'."
                : $"'xlclean {NameOf(command)}' takes no '{option}' option.";
        }

        if (option == KeepMetadataOption)
        {
            return inlineValue is null ? values.SetKeepMetadata() : $"Option '{option}' does not take a value.";
        }

        if (option == KeepVbaOption)
        {
            return inlineValue is null ? values.SetKeepVbaProject() : $"Option '{option}' does not take a value.";
        }

        string? value = inlineValue ?? ReadFollowingValue(arguments, ref index);
        if (string.IsNullOrWhiteSpace(value))
        {
            return $"Option '{option}' requires a value.";
        }

        return option switch
        {
            "-o" or "--output" => values.SetOutputDirectory(value),
            "-r" or "--start-row" => values.SetStartRow(value),
            "-x" or "--exclude" => values.AddExcludedPattern(value),
            "-s" or "--sheet" => values.AddSheetName(value),
            "--range" => values.AddKeptRange(value),
            "--profile" => values.SetProfileName(value),
            _ => throw new UnreachableException(),
        };
    }

    // Only a long option takes its value after '='.
    private static (string Option, string? InlineValue) SplitOption(string argument)
    {
        int equalsIndex = argument.IndexOf('=', StringComparison.Ordinal);
        return argument.StartsWith("--", StringComparison.Ordinal) && equalsIndex >= 0
            ? (argument[..equalsIndex], argument[(equalsIndex + 1)..])
            : (argument, null);
    }

    private static string? ReadFollowingValue(IReadOnlyList<string> arguments, ref int index)
    {
        if (index + 1 >= arguments.Count)
        {
            return null;
        }

        string value = arguments[index + 1];
        if (value.StartsWith('-'))
        {
            return null;
        }

        index++;
        return value;
    }

    /// <summary>The options read so far. Each method returns what is wrong with a value, or null.</summary>
    private sealed class OptionValues
    {
        public string? OutputDirectory { get; private set; }

        public string? ProfileName { get; private set; }

        public int? StartRow { get; private set; }

        public bool KeepVbaProject { get; private set; }

        public bool KeepMetadata { get; private set; }

        public List<string> ExcludedPatterns { get; } = [];

        public List<string> SheetNames { get; } = [];

        public Dictionary<string, CellArea> KeptRanges { get; } = new(StringComparer.OrdinalIgnoreCase);

        public string? SetOutputDirectory(string value)
        {
            if (OutputDirectory is not null)
            {
                return Repeated("--output");
            }

            OutputDirectory = value;
            return null;
        }

        public string? SetProfileName(string value)
        {
            if (ProfileName is not null)
            {
                return Repeated("--profile");
            }

            if (!CleaningProfile.IsValidName(value))
            {
                return $"Profile name '{value}' {CleaningProfile.NameRule}.";
            }

            ProfileName = value;
            return null;
        }

        public string? SetStartRow(string value)
        {
            if (StartRow is not null)
            {
                return Repeated("--start-row");
            }

            if (!FormulaRemovalRequest.TryParseStartRow(value, out int startRow, out string? error))
            {
                return error;
            }

            StartRow = startRow;
            return null;
        }

        public string? SetKeepMetadata()
        {
            if (KeepMetadata)
            {
                return Repeated(KeepMetadataOption);
            }

            KeepMetadata = true;
            return null;
        }

        public string? SetKeepVbaProject()
        {
            if (KeepVbaProject)
            {
                return Repeated(KeepVbaOption);
            }

            KeepVbaProject = true;
            return null;
        }

        public string? AddExcludedPattern(string value)
        {
            ExcludedPatterns.Add(value);
            return null;
        }

        // Excel compares sheet names ignoring case, so naming a sheet twice is a mistake.
        public string? AddSheetName(string value)
        {
            if (SheetNames.Contains(value, StringComparer.OrdinalIgnoreCase))
            {
                return SheetExtractionRequest.DuplicateSheetMessage(value);
            }

            SheetNames.Add(value);
            return null;
        }

        // The sheet is kept like a --sheet, so naming it again either way is a mistake.
        public string? AddKeptRange(string value)
        {
            if (!SheetRange.TryParse(value, out SheetRange? range, out string? error))
            {
                return error;
            }

            error = AddSheetName(range.Sheet);
            if (error is null)
            {
                KeptRanges.Add(range.Sheet, range.Range);
            }

            return error;
        }

        private static string Repeated(string option) => $"Option '{option}' was provided more than once.";
    }
}

/// <param name="OutputDirectory">The destination; null only for profiles, which writes no file.</param>
/// <param name="SheetNames">The worksheets extract keeps, from --sheet and --range in command-line order; empty for other commands.</param>
/// <param name="KeptRanges">The area extract keeps of each sheet named by --range; empty for other commands.</param>
/// <param name="KeepVbaProject">Whether extract keeps the VBA project; false for other commands.</param>
/// <param name="KeepMetadata">Whether run skips metadata cleanup.</param>
/// <param name="ProfileName">The profile run uses; null for other commands.</param>
internal sealed record CommandLineOptions(
    IReadOnlyList<string> InputPaths,
    string? OutputDirectory,
    int StartRow,
    IReadOnlyList<string> ExcludedSheetNamePatterns,
    IReadOnlyList<string> SheetNames,
    IReadOnlyDictionary<string, CellArea> KeptRanges,
    bool KeepVbaProject,
    bool KeepMetadata,
    string? ProfileName);

internal enum CliCommand
{
    Values,
    Styles,
    Extract,
    Run,
    Profiles,
    Upgrade,
}

internal enum CommandLineParseKind
{
    Success,
    Help,
    Version,
    Failure,
}

/// <param name="Command">
/// The command the arguments selected. For help it chooses between root and
/// command help; for a failure it is null when no valid command was given.
/// </param>
/// <param name="Options">The workbook options of a successful command other than upgrade.</param>
/// <param name="CheckOnly">Whether a successful upgrade command only reports.</param>
internal sealed record CommandLineParseResult(
    CommandLineParseKind Kind,
    CliCommand? Command,
    CommandLineOptions? Options,
    string? ErrorMessage,
    bool CheckOnly = false)
{
    public static CommandLineParseResult Upgrade(bool checkOnly) =>
        new(CommandLineParseKind.Success, CliCommand.Upgrade, null, null, checkOnly);

    public static CommandLineParseResult Success(CliCommand command, CommandLineOptions options) =>
        new(CommandLineParseKind.Success, command, options, null);

    public static CommandLineParseResult Help(CliCommand? command) =>
        new(CommandLineParseKind.Help, command, null, null);

    public static CommandLineParseResult Version() =>
        new(CommandLineParseKind.Version, null, null, null);

    public static CommandLineParseResult Failure(string message, CliCommand? command) =>
        new(CommandLineParseKind.Failure, command, null, message);

    public static CommandLineParseResult Failure(CliCommand command, string message) =>
        Failure(message, command);
}
