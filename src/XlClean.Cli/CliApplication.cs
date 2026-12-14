namespace XlClean.Cli;

using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Security;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using XlClean.Core;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;
using XlClean.Update;

internal delegate Task<FormulaRemovalBatchResult> FormulaRemovalConverter(
    FormulaRemovalRequest request,
    IProgress<WorkbookProgress>? progress,
    CancellationToken cancellationToken);

internal delegate Task<StyleCleanupBatchResult> StyleCleanupConverter(
    StyleCleanupRequest request,
    IProgress<WorkbookProgress>? progress,
    CancellationToken cancellationToken);

internal delegate Task<SheetExtractionBatchResult> SheetExtractor(
    SheetExtractionRequest request,
    IProgress<WorkbookProgress>? progress,
    CancellationToken cancellationToken);

internal delegate Task<IReadOnlyList<ProfileFileResult<ProfileRunChanges>>> ProfileRunner(
    ProfileRunRequest request,
    IProgress<WorkbookProgress>? progress,
    CancellationToken cancellationToken);

internal delegate Task<IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>>> ProfileLister(
    ProfileListRequest request,
    IProgress<WorkbookProgress>? progress,
    CancellationToken cancellationToken);

/// <summary>Checks for, or installs, the latest release over this executable.</summary>
internal delegate Task<UpdateCheckResult> UpgradeRunner(bool checkOnly, CancellationToken cancellationToken);

/// <summary>The engine behind each command; tests replace the ones they observe.</summary>
internal sealed record CommandEngines
{
    public FormulaRemovalConverter Values { get; init; } = FormulaRemovalEngine.ConvertAsync;

    public StyleCleanupConverter Styles { get; init; } = StyleCleanupEngine.CleanAsync;

    public SheetExtractor Extract { get; init; } = SheetExtractionEngine.ExtractAsync;

    public ProfileRunner Run { get; init; } = ProfileEngine.RunAsync;

    public ProfileLister Profiles { get; init; } = ProfileEngine.ListAsync;

    public UpgradeRunner Upgrade { get; init; } = CliApplication.RunUpgradeAsync;
}

internal static class CliApplication
{
    public const int SuccessExitCode = 0;
    public const int ConversionFailureExitCode = 1;
    public const int UsageErrorExitCode = 2;
    public const int CanceledExitCode = 130;

    private const string CommandName = "xlclean";

    private const string RootHelpText =
        """
        Clean Excel workbooks into new files without modifying the originals.

        Usage:
          xlclean <command> [options] <workbook>...
          xlclean <command> --help

        Commands:
          values    Replace formulas with their last saved cached values.
          styles    Remove unused cell styles and formats, and merge identical formats.
          extract   Keep only the named worksheets; freeze formulas that read the rest.
          run       Clean each workbook by a named profile from its own _xlclean sheet.
          profiles  Check each workbook's _xlclean sheet and list its profiles.
          upgrade   Install the latest xlclean release over this executable.

        Options:
          -h, --help     Show this help, or a command's help after its name.
              --version  Show the version.

        Output: every command run writes one JSON document on stdout, followed by
        a newline; stderr stays empty.
          ok       true only when every workbook succeeded (exit code 0).
          version  The version of this executable.
          command  The command that ran, or null when no valid command was given.
          files    One entry per attempted workbook, in request order: input, status
                   ("converted" or "failed"), output (the published path), failure
                   (kind and message), changes (what the command changed, see its
                   help; null for a failed workbook), warnings. profiles publishes
                   nothing; see 'xlclean profiles --help' for its entries.
          summary  total, succeeded, failed, canceled.
          error    Set when the invocation itself failed (kind "usage" or
                   "unexpected"); files is then empty.
        upgrade reports an "upgrade" object instead of files and summary; see
        'xlclean upgrade --help'.

        Exit codes:
          0  Every workbook succeeded, or help or version was printed.
          1  One or more workbooks failed, or the run failed (see error).
          2  Command-line usage error.
        130  Canceled; files completed before cancellation are still reported.

        Sources and existing outputs are never overwritten, so read each output
        path from the result instead of predicting its name.

        """;

    private const string StylesHelpText =
        """
        Remove unused custom cell styles and unused cell formats, and merge cell formats
        that look identical, without changing how any cell looks. Use it when Excel
        reports too many different cell formats or a workbook carries thousands of
        copied styles.

        Usage:
          xlclean styles --output <directory> <workbook>...

        Options:
          -o, --output <directory>  Required destination directory.
          -h, --help                Show this help.
              --version             Show the version.
          --                        Treat every later argument as a workbook path.

        Input: .xlsx, .xlsm, and .xlsb workbooks. Each output keeps its input format.

        Kept: built-in styles, styles a table names, styles cells use, and every
        number format, font, fill, border, and conditional format. Before an output
        is published, every cell is checked to look exactly as in the source.

        changes: cellStyles and cellFormats ({ "before": n, "after": n }),
          mergedCellFormats.

        Failure kinds: invalid-input, invalid-workbook, file-access, unexpected,
          unsupported-workbook-content (macro sheets, shared-workbook history, Strict
          Open XML, .xlsb cell records this tool does not know).

        Warnings: a workbook with macros lost custom styles a macro might apply by
        name; the cleaned workbook still exceeds Excel's format limit; the output
        still contains the _xlclean rule sheet.

        Run 'xlclean --help' for the output document and exit codes.

        """;

    private const string ExtractHelpText =
        """
        Keep only the named worksheets of each workbook, or one area of a worksheet.
        Formulas among the kept cells stay; a formula that reads a removed sheet, a
        cell outside a kept area, another workbook, or a defined name that is
        removed is replaced by its last saved value.

        Usage:
          xlclean extract --output <directory> (--sheet <name> | --range <sheet>!<area>)... [--keep-vba] <workbook>...

        Options:
          -o, --output <directory>  Required destination directory.
          -s, --sheet <name>        Worksheet to keep; repeat for more. Whole name, case
                                    ignored. Kept sheets stay in workbook order. Write a
                                    name that starts with '-' as --sheet=<name>.
              --range <sheet>!<area>
                                    Worksheet to keep with only the cells of <area>
                                    (A1, A1:F200, A:C, or 1:10; no '$'); repeat for other
                                    sheets. Cells keep their addresses. Split at the last
                                    '!'. A sheet is named once, by --sheet or --range.
              --keep-vba            Keep the VBA project unchanged instead of removing it.
          -h, --help                Show this help.
              --version             Show the version.
          --                        Treat every later argument as a workbook path.

        Input: .xlsx, .xlsm, and .xlsb workbooks; every workbook must have every
        named sheet. Each output keeps its input format.

        Ranges: on a sheet named by --range, rows and cells outside the area are
        deleted; merged cells, hyperlinks, conditional formats, data validations,
        and cell watches wholly outside it are dropped; and the used range shrinks
        to the cells left. Column widths, views, print settings, and protection
        stay. A formula that reads a cell outside the area, or whose array, shared
        formula, or data table reaches outside it, is frozen. While any --range is
        set, a formula on every kept sheet is also frozen when it calls OFFSET,
        SUMIF, AVERAGEIF, LOOKUP, CELL, ABSREF, ACTIVE.CELL, or SELECTION, or joins
        a computed operand with ':' (A1:INDEX(B:B,5)), because what it reads is not
        written in it. A defined name is removed when it reads outside an area,
        does either of those, holds a relative reference to a sheet named by
        --range, or holds an unqualified or bare '!' reference (!A1), which reads
        whatever sheet uses the name.

        Frozen: a formula on a kept sheet that reads a removed sheet (also through a
        3-D range spanning one, a table on one, or a defined name that reads one),
        another workbook, or calls INDIRECT or another function that depends on the
        set of sheets (SHEET, SHEETS, GET.CELL, GET.WORKBOOK, EVALUATE, TEXTREF,
        GET.DOCUMENT, NAMES, GET.DEF), or that cannot be read; when the VBA project
        is removed, a formula that calls a function Excel does not define (a VBA or
        add-in function), directly or through a defined name; every data table,
        once anything else is frozen; and every spill reference (A1#), once an
        array formula is frozen.
        Removed: the other sheets, defined names that read them, table formula
        definitions that read them, links to other workbooks, pivot caches of this
        workbook's ranges that no kept pivot table uses, the calculation chain,
        unused shared strings, the sheet list in the document properties, the
        thumbnail, web-publish entries, and the VBA project with its signatures
        (unless --keep-vba). A macro-enabled workbook keeps its extension; shapes,
        controls, and a custom ribbon that call macros stay but no longer work.
        When anything was removed or frozen, Excel recalculates on open. Not
        cleaned: custom XML, rich data, document properties, printer settings,
        unused styles, and pivot caches of external data, OLAP cubes,
        consolidations, or scenarios. A project kept with --keep-vba is not
        rewritten or checked and may refer to removed sheets. Before an output is
        published, every kept cell is checked against the source, every reference
        re-read, and every part, relationship, and defined name not removed above
        is checked to remain.

        changes: keptSheets and removedSheets (names in workbook order),
          frozenFormulas, removedDefinedNames, removedExternalLinks,
          removedTableFormulaDefinitions, removedVbaProject (true when the
          source had a VBA project and the output does not), keptRanges (sheet
          and range of each --range, in workbook order), removedCells (cells
          deleted outside the kept ranges).

        Failure kinds: invalid-input (a sheet is missing, or every kept sheet is
          hidden), missing-cached-value, invalid-workbook, file-access, unexpected,
          unsupported-workbook-content (a named sheet is not a worksheet; a
          conditional format, data validation, chart, sparkline, form control,
          linked picture, or pivot table on a kept sheet reads what is removed or a
          spill reference to a frozen array; slicers, timelines, a Power Pivot data
          model, or pivot tables outside the sheets; .xlsb custom views and records
          this tool does not know; with --range, a table, pivot table, auto filter,
          drawing, comment, control, sparkline, or scenario not fully inside the
          area, other content that crosses its edge, custom views, or content
          this tool cannot place on the sheet).

        Warnings: manual calculation mode; formulas frozen because they call
        INDIRECT; conditional formats, data validations, or other formulas outside
        the cells that call INDIRECT and were kept unchecked; hyperlinks to removed
        sheets; with --range, hyperlinks to deleted cells outside the kept areas;
        formulas frozen because they call functions from the removed VBA project
        (count), and such formulas kept outside the cells (count); the VBA project
        was removed; shapes or controls on the kept sheets that no longer run
        their macros (count); a custom ribbon whose macro buttons no longer work;
        with --keep-vba, the kept project was not checked and may refer to
        removed sheets; the output still contains the _xlclean rule sheet.

        The tool does not calculate formulas. Recalculate and save workbooks in
        Excel before use.

        Run 'xlclean --help' for the output document and exit codes.

        """;

    private const string RunHelpText =
        """
        Clean each workbook by a named profile from the rules it carries in its own
        _xlclean sheet, and publish one output for each. A profile always extracts,
        which removes the _xlclean sheet and, without a keep-vba row, the VBA
        project. It then replaces formulas and cleans styles when its rows turn those
        steps on.

        Usage:
          xlclean run --profile <name> --output <directory> [--keep-metadata] <workbook>...

        Options:
              --profile <name>      Required profile; case ignored. Letters, digits,
                                    '-', and '_'.
              --keep-metadata       Skip removal of author, last editor, company,
                                    manager, custom properties, workbook absPath,
                                    web extensions, wrn.* names and empty Power Query.
          -o, --output <directory>  Required destination directory.
          -h, --help                Show this help.
              --version             Show the version.
          --                        Treat every later argument as a workbook path.

        Input: .xlsx, .xlsm, and .xlsb workbooks, each with a worksheet named _xlclean
        (it may be hidden). Each output keeps its input format and is named after the
        profile, Book_<name>.xlsx, with a number when that name is taken.

        The _xlclean sheet:
          A1 xlclean, B1 1 (the schema version).
          Row 2: the headers profile, step, option, value in A:D.
          From row 3: one setting in each row. Blank rows are skipped, and columns
          from E on are ignored, so they can hold notes.

          profile   step      option      value
          client    extract   sheet       Summary
          client    extract   range       Data!A1:F200
          client    values
          client    styles
          internal  values    start-row   2
          internal  values    exclude     TF

          extract   sheet <name> and range <sheet>!<area> (repeat for more sheets),
                    keep-vba yes. Without a sheet or range, every sheet but _xlclean
                    is kept.
          values    start-row <number>, exclude <pattern> (repeat for more).
          styles    No option.
          A row with a blank option turns its step on with its defaults; so does a
          row with an option. Each option means what the option of 'xlclean extract'
          or 'xlclean values' means. Type every rule as text or a number: a formula
          or anything unrecognized, in any profile, fails the workbook.

        Steps run in the order extract, values, styles on one temporary copy, whatever
        the order of the rows, and each is verified as its own command verifies it.

        changes: profile (the name as given), extract, values, styles (each step's
          changes or null if skipped), and removedMetadata (categories removed).

        Failure kinds: those of 'xlclean extract', 'xlclean values', and 'xlclean
          styles'. invalid-input also covers a workbook without an _xlclean sheet or
          without the profile, and a sheet with anything unrecognized. A workbook
          'xlclean extract' refuses fails every profile; so does a chart sheet,
          unless the profile names the sheets to keep.

        Warnings: those of every step the profile ran.

        The tool does not calculate formulas. Recalculate and save workbooks in
        Excel before use.

        Run 'xlclean profiles --help' to check the rules before a run, and 'xlclean
        --help' for the output document and exit codes.

        """;

    private const string ProfilesHelpText =
        """
        Check the _xlclean sheet of each workbook and list its profiles with their
        steps and options. Writes no file. See 'xlclean run --help' for the sheet.

        Usage:
          xlclean profiles <workbook>...

        Options:
          -h, --help     Show this help.
              --version  Show the version.
          --             Treat every later argument as a workbook path.

        Input: .xlsx, .xlsm, and .xlsb workbooks.

        files: each entry has status "valid" or "failed"; output and changes are
          always null, because nothing is written. It adds profiles, null for a
          failed workbook: one object for each profile, in the order of their first
          rows.
            name     The profile name.
            extract  sheets (names), ranges (sheet and range), keepVba. With neither
                     sheets nor ranges, every sheet but _xlclean is kept.
            values   startRow and exclude (patterns), or null when the step is off.
            styles   {}, or null when the step is off.

        Failure kinds: invalid-input (no _xlclean sheet, anything in it this tool does
          not recognize, or a profile that names a missing sheet or keeps only hidden
          ones), unsupported-workbook-content (a profile keeps a sheet that is not a
          worksheet, or the workbook has a structure 'xlclean extract' does not read,
          such as a file saved as Strict Open XML), invalid-workbook, file-access,
          unexpected.

        A valid profile can still fail a run on what its steps find, such as content
        'xlclean extract' refuses or a formula without a saved value.

        Run 'xlclean --help' for the output document and exit codes.

        """;

    private const string UpgradeHelpText =
        """
        Install the latest stable xlclean release over this executable.

        Usage:
          xlclean upgrade [--check]

        Options:
              --check    Report the latest release without downloading or changing
                         anything.
          -h, --help     Show this help.
              --version  Show the version.

        Only an executable installed unchanged from a release can upgrade: its
        SHA-256 must match its release manifest. The new archive must match the
        new release's manifest and SHA256SUMS.txt, and the new executable must
        report the new version before it replaces this one. A failed replacement
        restores the previous executable. Only this command contacts github.com.
        Releases before 4.2.0 cannot upgrade themselves; install a newer release
        once as the README describes.

        Output: one JSON document on stdout, followed by a newline.
          ok, version, command  As for every command.
          upgrade  checkOnly, current, latest, updateAvailable, updated (true when
                   this run installed latest), executable (the installed path),
                   release (the release page). null when error is set.
          error    kind, message, help. Kinds: usage, unsupported-installation,
                   network, invalid-release, verification-failed, busy,
                   upgrade-failed, recovery-required, canceled, unexpected.

        Exit codes:
          0  Checked or upgraded, including when already up to date.
          1  The check or upgrade failed (see error).
          2  Command-line usage error.
        130  Canceled.

        """;

    private const string ValuesHelpText =
        """
        Replace Excel formulas with their last saved cached values.

        Usage:
          xlclean values --output <directory> [options] <workbook>...

        Options:
          -o, --output <directory>  Required destination directory.
          -r, --start-row <number>  First row to convert (default: 1).
          -x, --exclude <pattern>   Keep sheets whose name contains this text; repeatable.
          -h, --help                Show this help.
              --version             Show the version.
          --                        Treat every later argument as a workbook path.

        Input: .xlsx, .xlsm, and .xlsb workbooks. Each output keeps its input format.

        changes: removedFormulas, removedTableFormulaDefinitions, processedSheets,
          excludedSheets.

        Failure kinds: invalid-input, missing-cached-value,
          formula-range-crosses-boundary, invalid-workbook, file-access, unexpected.

        Warnings: manual calculation mode; the output still contains the _xlclean
        rule sheet.

        The tool does not calculate formulas. Recalculate and save workbooks in
        Excel before use.

        Run 'xlclean --help' for the output document and exit codes.

        """;

    // Paths and messages are routinely Korean and quote option names. The
    // relaxed encoder leaves both unescaped, which keeps the document readable
    // to people and agents; it is only unsafe when embedded in HTML, and stdout
    // is not.
    private static readonly JsonWriterOptions WriterOptions = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    public static string Version { get; } = ReadVersion();

    public static Task<int> RunAsync(
        IReadOnlyList<string> arguments,
        TextWriter standardOutput,
        TextWriter standardError,
        CancellationToken cancellationToken) =>
        RunAsync(arguments, standardOutput, standardError, new CommandEngines(), cancellationToken);

    [SuppressMessage(
        "Design",
        "CA1031:Do not catch general exception types",
        Justification = "The process boundary reports unexpected failures without emitting unstable stack traces.")]
    internal static async Task<int> RunAsync(
        IReadOnlyList<string> arguments,
        TextWriter standardOutput,
        TextWriter standardError,
        CommandEngines engines,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(arguments);
        ArgumentNullException.ThrowIfNull(standardOutput);
        ArgumentNullException.ThrowIfNull(standardError);
        ArgumentNullException.ThrowIfNull(engines);

        CommandLineParseResult parseResult = CommandLineParser.Parse(arguments);
        if (parseResult.Kind == CommandLineParseKind.Help)
        {
            string help = parseResult.Command switch
            {
                null => RootHelpText,
                CliCommand.Values => ValuesHelpText,
                CliCommand.Styles => StylesHelpText,
                CliCommand.Extract => ExtractHelpText,
                CliCommand.Run => RunHelpText,
                CliCommand.Profiles => ProfilesHelpText,
                CliCommand.Upgrade => UpgradeHelpText,
                _ => throw new UnreachableException(),
            };
            await standardOutput.WriteAsync(help.ReplaceLineEndings("\n")).ConfigureAwait(false);
            return SuccessExitCode;
        }

        if (parseResult.Kind == CommandLineParseKind.Version)
        {
            await standardOutput.WriteAsync($"{CommandName} {Version}\n").ConfigureAwait(false);
            return SuccessExitCode;
        }

        if (parseResult.Kind == CommandLineParseKind.Failure && parseResult.Command == CliCommand.Upgrade)
        {
            await WriteUpgradeError(
                standardOutput,
                "usage",
                parseResult.ErrorMessage!,
                HelpHint(CliCommand.Upgrade)).ConfigureAwait(false);
            return UsageErrorExitCode;
        }

        if (parseResult.Kind == CommandLineParseKind.Failure)
        {
            await WriteInvocationError(
                standardOutput,
                parseResult.Command,
                "usage",
                parseResult.ErrorMessage!,
                HelpHint(parseResult.Command)).ConfigureAwait(false);
            return UsageErrorExitCode;
        }

        CliCommand command = parseResult.Command!.Value;
        if (command == CliCommand.Upgrade)
        {
            return await RunUpgradeCommand(standardOutput, engines.Upgrade, parseResult.CheckOnly, cancellationToken)
                .ConfigureAwait(false);
        }

        CommandLineOptions options = parseResult.Options!;
        Func<Task<IReadOnlyList<FileReport>>> run;
        try
        {
            run = command switch
            {
                CliCommand.Values => RunValues(
                    new FormulaRemovalRequest(
                        options.InputPaths,
                        options.OutputDirectory!,
                        options.StartRow,
                        options.ExcludedSheetNamePatterns),
                    engines.Values,
                    cancellationToken),
                CliCommand.Styles => RunStyles(
                    new StyleCleanupRequest(options.InputPaths, options.OutputDirectory!),
                    engines.Styles,
                    cancellationToken),
                CliCommand.Extract => RunExtract(
                    new SheetExtractionRequest(options.InputPaths, options.OutputDirectory!, options.SheetNames)
                    {
                        KeptRanges = options.KeptRanges,
                        KeepVbaProject = options.KeepVbaProject,
                    },
                    engines.Extract,
                    cancellationToken),
                CliCommand.Run => RunProfile(
                    new ProfileRunRequest(options.InputPaths, options.OutputDirectory!, options.ProfileName!)
                    {
                        KeepMetadata = options.KeepMetadata,
                    },
                    engines.Run,
                    cancellationToken),
                CliCommand.Profiles => ListProfiles(
                    new ProfileListRequest(options.InputPaths),
                    engines.Profiles,
                    cancellationToken),
                _ => throw new UnreachableException(),
            };
        }
        catch (Exception exception) when (
            exception is ArgumentException or NotSupportedException or PathTooLongException or SecurityException)
        {
            await WriteInvocationError(
                standardOutput,
                command,
                "usage",
                exception.Message,
                HelpHint(command)).ConfigureAwait(false);
            return UsageErrorExitCode;
        }

        try
        {
            IReadOnlyList<FileReport> files = await run().ConfigureAwait(false);
            await WriteBatchResult(standardOutput, command, files, canceled: false).ConfigureAwait(false);
            return files.All(file => file.Succeeded) ? SuccessExitCode : ConversionFailureExitCode;
        }
        catch (CommandCanceledException exception) when (cancellationToken.IsCancellationRequested)
        {
            await WriteBatchResult(standardOutput, command, exception.Completed, canceled: true).ConfigureAwait(false);
            return CanceledExitCode;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            await WriteBatchResult(standardOutput, command, [], canceled: true).ConfigureAwait(false);
            return CanceledExitCode;
        }
        catch (Exception exception)
        {
            await WriteInvocationError(
                standardOutput,
                command,
                "unexpected",
                exception.Message,
                "Check paths and permissions, then retry.").ConfigureAwait(false);
            return ConversionFailureExitCode;
        }
    }

    [SuppressMessage(
        "Design",
        "CA1031:Do not catch general exception types",
        Justification = "The process boundary reports unexpected failures without emitting unstable stack traces.")]
    private static async Task<int> RunUpgradeCommand(
        TextWriter output,
        UpgradeRunner upgrader,
        bool checkOnly,
        CancellationToken cancellationToken)
    {
        UpdateCheckResult result;
        try
        {
            result = await upgrader(checkOnly, cancellationToken).ConfigureAwait(false);
        }
        catch (UpdateException exception)
        {
            await WriteUpgradeError(
                output,
                FormatUpdateErrorKind(exception.Kind),
                exception.Message,
                exception.Hint ?? "Retry later.").ConfigureAwait(false);
            return ConversionFailureExitCode;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            await WriteUpgradeError(
                output,
                "canceled",
                "The upgrade was canceled; the installation was not changed.",
                "Run xlclean upgrade again.").ConfigureAwait(false);
            return CanceledExitCode;
        }
        catch (Exception exception)
        {
            await WriteUpgradeError(
                output,
                "unexpected",
                exception.Message,
                "Run xlclean --version to confirm the installation, then retry.").ConfigureAwait(false);
            return ConversionFailureExitCode;
        }

        await WriteDocument(output, writer =>
        {
            writer.WriteBoolean("ok", true);
            writer.WriteString("version", Version);
            writer.WriteString("command", FormatCommand(CliCommand.Upgrade));
            writer.WriteStartObject("upgrade");
            writer.WriteBoolean("checkOnly", checkOnly);
            writer.WriteString("current", result.Current.ToString());
            writer.WriteString("latest", result.Latest.ToString());
            writer.WriteBoolean("updateAvailable", result.UpdateAvailable);
            writer.WriteBoolean("updated", !checkOnly && result.UpdateAvailable);
            writer.WriteString("executable", result.ExecutablePath);
            writer.WriteString("release", result.ReleasePage.AbsoluteUri);
            writer.WriteEndObject();
            writer.WriteNull("error");
        }).ConfigureAwait(false);
        return SuccessExitCode;
    }

    internal static async Task<UpdateCheckResult> RunUpgradeAsync(bool checkOnly, CancellationToken cancellationToken)
    {
        using SelfUpdater updater = new(UpdateTarget.ForCurrentProcess(UpdateProduct.Cli, Version));
        return checkOnly
            ? await updater.CheckAsync(cancellationToken).ConfigureAwait(false)
            : await updater.UpgradeAsync(null, cancellationToken).ConfigureAwait(false);
    }

    private static Task WriteUpgradeError(TextWriter output, string kind, string message, string help) =>
        WriteDocument(output, writer =>
        {
            writer.WriteBoolean("ok", false);
            writer.WriteString("version", Version);
            writer.WriteString("command", FormatCommand(CliCommand.Upgrade));
            writer.WriteNull("upgrade");
            writer.WriteStartObject("error");
            writer.WriteString("kind", kind);
            writer.WriteString("message", message);
            writer.WriteString("help", help);
            writer.WriteEndObject();
        });

    private static string FormatUpdateErrorKind(UpdateErrorKind kind) =>
        kind switch
        {
            UpdateErrorKind.UnsupportedInstallation => "unsupported-installation",
            UpdateErrorKind.Network => "network",
            UpdateErrorKind.InvalidRelease => "invalid-release",
            UpdateErrorKind.VerificationFailed => "verification-failed",
            UpdateErrorKind.Busy => "busy",
            UpdateErrorKind.UpgradeFailed => "upgrade-failed",
            UpdateErrorKind.RecoveryRequired => "recovery-required",
            _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, null),
        };

    private static Func<Task<IReadOnlyList<FileReport>>> RunValues(
        FormulaRemovalRequest request,
        FormulaRemovalConverter converter,
        CancellationToken cancellationToken) =>
        async () =>
        {
            try
            {
                return ToReports(await converter(request, null, cancellationToken).ConfigureAwait(false));
            }
            catch (FormulaRemovalCanceledException exception) when (cancellationToken.IsCancellationRequested)
            {
                throw new CommandCanceledException(ToReports(exception.CompletedResult), exception);
            }
        };

    private static Func<Task<IReadOnlyList<FileReport>>> RunStyles(
        StyleCleanupRequest request,
        StyleCleanupConverter cleaner,
        CancellationToken cancellationToken) =>
        async () =>
        {
            try
            {
                return ToReports(await cleaner(request, null, cancellationToken).ConfigureAwait(false));
            }
            catch (StyleCleanupCanceledException exception) when (cancellationToken.IsCancellationRequested)
            {
                throw new CommandCanceledException(ToReports(exception.CompletedResult), exception);
            }
        };

    private static Func<Task<IReadOnlyList<FileReport>>> RunExtract(
        SheetExtractionRequest request,
        SheetExtractor extractor,
        CancellationToken cancellationToken) =>
        async () =>
        {
            try
            {
                return ToReports(await extractor(request, null, cancellationToken).ConfigureAwait(false));
            }
            catch (SheetExtractionCanceledException exception) when (cancellationToken.IsCancellationRequested)
            {
                throw new CommandCanceledException(ToReports(exception.CompletedResult), exception);
            }
        };

    private static Func<Task<IReadOnlyList<FileReport>>> RunProfile(
        ProfileRunRequest request,
        ProfileRunner runner,
        CancellationToken cancellationToken) =>
        async () =>
        {
            try
            {
                return ToReports(await runner(request, null, cancellationToken).ConfigureAwait(false));
            }
            catch (ProfileBatchCanceledException<ProfileRunChanges> exception) when (cancellationToken.IsCancellationRequested)
            {
                throw new CommandCanceledException(ToReports(exception.Completed), exception);
            }
        };

    private static Func<Task<IReadOnlyList<FileReport>>> ListProfiles(
        ProfileListRequest request,
        ProfileLister lister,
        CancellationToken cancellationToken) =>
        async () =>
        {
            try
            {
                return ToReports(await lister(request, null, cancellationToken).ConfigureAwait(false));
            }
            catch (ProfileBatchCanceledException<IReadOnlyList<CleaningProfile>> exception) when (cancellationToken.IsCancellationRequested)
            {
                throw new CommandCanceledException(ToReports(exception.Completed), exception);
            }
        };

    private static FileReport[] ToReports(FormulaRemovalBatchResult result) =>
        [.. result.Files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Succeeded
                ? writer => WriteValuesChanges(
                    writer,
                    file.RemovedFormulaCount,
                    file.RemovedTableFormulaDefinitionCount,
                    file.ProcessedSheetCount,
                    file.ExcludedSheetCount)
                : null,
            file.Warnings))];

    private static FileReport[] ToReports(StyleCleanupBatchResult result) =>
        [.. result.Files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Changes is { } changes ? writer => WriteStylesChanges(writer, changes) : null,
            file.Warnings))];

    private static FileReport[] ToReports(SheetExtractionBatchResult result) =>
        [.. result.Files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Changes is { } changes ? writer => WriteExtractChanges(writer, changes) : null,
            file.Warnings))];

    private static FileReport[] ToReports(IReadOnlyList<ProfileFileResult<ProfileRunChanges>> files) =>
        [.. files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Report is { } changes ? writer => WriteRunChanges(writer, changes) : null,
            file.Warnings))];

    private static FileReport[] ToReports(IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>> files) =>
        [.. files.Select(file => new FileReport(
            file.InputPath,
            null,
            file.FailureKind,
            file.ErrorMessage,
            null,
            file.Warnings)
        {
            Profiles = file.Report,
        })];

    private static void WriteValuesChanges(
        Utf8JsonWriter writer,
        int removedFormulas,
        int removedTableFormulaDefinitions,
        int processedSheets,
        int excludedSheets)
    {
        writer.WriteNumber("removedFormulas", removedFormulas);
        writer.WriteNumber("removedTableFormulaDefinitions", removedTableFormulaDefinitions);
        writer.WriteNumber("processedSheets", processedSheets);
        writer.WriteNumber("excludedSheets", excludedSheets);
    }

    private static void WriteStylesChanges(Utf8JsonWriter writer, StyleCleanupChanges changes)
    {
        WriteBeforeAfter(writer, "cellStyles", changes.CellStylesBefore, changes.CellStylesAfter);
        WriteBeforeAfter(writer, "cellFormats", changes.CellFormatsBefore, changes.CellFormatsAfter);
        writer.WriteNumber("mergedCellFormats", changes.MergedCellFormats);
    }

    private static void WriteExtractChanges(Utf8JsonWriter writer, SheetExtractionChanges changes)
    {
        WriteNames(writer, "keptSheets", changes.KeptSheets);
        WriteNames(writer, "removedSheets", changes.RemovedSheets);
        writer.WriteNumber("frozenFormulas", changes.FrozenFormulas);
        writer.WriteNumber("removedDefinedNames", changes.RemovedDefinedNames);
        writer.WriteNumber("removedExternalLinks", changes.RemovedExternalLinks);
        writer.WriteNumber("removedTableFormulaDefinitions", changes.RemovedTableFormulaDefinitions);
        writer.WriteBoolean("removedVbaProject", changes.RemovedVbaProject);
        WriteRanges(writer, "keptRanges", changes.KeptRanges);
        writer.WriteNumber("removedCells", changes.RemovedCells);
    }

    // Each step reports what its own command reports, and null when the profile does not run it.
    private static void WriteRunChanges(Utf8JsonWriter writer, ProfileRunChanges changes)
    {
        writer.WriteString("profile", changes.Profile);
        WriteObjectOrNull(writer, "extract", () => WriteExtractChanges(writer, changes.Extract));
        WriteObjectOrNull(writer, "values", changes.Values is { } values
            ? () => WriteValuesChanges(
                writer,
                values.RemovedFormulaCount,
                values.RemovedTableFormulaDefinitionCount,
                values.ProcessedSheetCount,
                values.ExcludedSheetCount)
            : null);
        WriteObjectOrNull(writer, "styles", changes.Styles is { } styles ? () => WriteStylesChanges(writer, styles) : null);
        WriteNames(writer, "removedMetadata", changes.RemovedMetadata);
    }

    private static void WriteProfile(Utf8JsonWriter writer, CleaningProfile profile)
    {
        writer.WriteStartObject();
        writer.WriteString("name", profile.Name);
        WriteObjectOrNull(writer, "extract", () =>
        {
            WriteNames(writer, "sheets", profile.Extract.Sheets);
            WriteRanges(writer, "ranges", profile.Extract.Ranges);
            writer.WriteBoolean("keepVba", profile.Extract.KeepVbaProject);
        });
        WriteObjectOrNull(writer, "values", profile.Values is { } values
            ? () =>
            {
                writer.WriteNumber("startRow", values.StartRow);
                WriteNames(writer, "exclude", values.ExcludedSheetNamePatterns);
            }
        : null);
        WriteObjectOrNull(writer, "styles", profile.CleansStyles ? () => { } : null);
        writer.WriteEndObject();
    }

    private static void WriteObjectOrNull(Utf8JsonWriter writer, string name, Action? writeProperties)
    {
        if (writeProperties is null)
        {
            writer.WriteNull(name);
            return;
        }

        writer.WriteStartObject(name);
        writeProperties();
        writer.WriteEndObject();
    }

    private static void WriteRanges(Utf8JsonWriter writer, string name, IReadOnlyList<SheetRange> ranges)
    {
        writer.WriteStartArray(name);
        foreach (SheetRange range in ranges)
        {
            writer.WriteStartObject();
            writer.WriteString("sheet", range.Sheet);
            writer.WriteString("range", range.Range.ToString());
            writer.WriteEndObject();
        }

        writer.WriteEndArray();
    }

    private static void WriteNames(Utf8JsonWriter writer, string name, IReadOnlyList<string> values)
    {
        writer.WriteStartArray(name);
        foreach (string value in values)
        {
            writer.WriteStringValue(value);
        }

        writer.WriteEndArray();
    }

    private static void WriteBeforeAfter(Utf8JsonWriter writer, string name, int before, int after)
    {
        writer.WriteStartObject(name);
        writer.WriteNumber("before", before);
        writer.WriteNumber("after", after);
        writer.WriteEndObject();
    }

    private static Task WriteBatchResult(
        TextWriter output,
        CliCommand command,
        IReadOnlyList<FileReport> files,
        bool canceled) =>
        WriteDocument(output, writer =>
        {
            int succeeded = files.Count(file => file.Succeeded);
            writer.WriteBoolean("ok", !canceled && succeeded == files.Count);
            writer.WriteString("version", Version);
            writer.WriteString("command", FormatCommand(command));
            writer.WriteStartArray("files");
            foreach (FileReport file in files)
            {
                writer.WriteStartObject();
                writer.WriteString("input", file.InputPath);
                writer.WriteString("status", !file.Succeeded ? "failed" : command == CliCommand.Profiles ? "valid" : "converted");
                writer.WriteString("output", file.OutputPath);
                if (file.Succeeded)
                {
                    writer.WriteNull("failure");
                }
                else
                {
                    writer.WriteStartObject("failure");
                    writer.WriteString("kind", FormatFailureKind(file.FailureKind));
                    writer.WriteString("message", file.ErrorMessage ?? string.Empty);
                    writer.WriteEndObject();
                }

                // A file that published nothing has no changes to report.
                WriteObjectOrNull(writer, "changes", file.WriteChanges is { } writeChanges ? () => writeChanges(writer) : null);
                if (command == CliCommand.Profiles)
                {
                    WriteProfiles(writer, file.Profiles);
                }

                writer.WriteStartArray("warnings");
                foreach (string warning in file.Warnings)
                {
                    writer.WriteStringValue(warning);
                }

                writer.WriteEndArray();
                writer.WriteEndObject();
            }

            writer.WriteEndArray();
            WriteSummary(writer, files.Count, succeeded, files.Count - succeeded, canceled);
            writer.WriteNull("error");
        });

    private static void WriteProfiles(Utf8JsonWriter writer, IReadOnlyList<CleaningProfile>? profiles)
    {
        if (profiles is null)
        {
            writer.WriteNull("profiles");
            return;
        }

        writer.WriteStartArray("profiles");
        foreach (CleaningProfile profile in profiles)
        {
            WriteProfile(writer, profile);
        }

        writer.WriteEndArray();
    }

    private static Task WriteInvocationError(
        TextWriter output,
        CliCommand? command,
        string kind,
        string message,
        string help) =>
        WriteDocument(output, writer =>
        {
            writer.WriteBoolean("ok", false);
            writer.WriteString("version", Version);
            if (command is { } known)
            {
                writer.WriteString("command", FormatCommand(known));
            }
            else
            {
                writer.WriteNull("command");
            }

            writer.WriteStartArray("files");
            writer.WriteEndArray();
            WriteSummary(writer, total: 0, succeeded: 0, failed: 0, canceled: false);
            writer.WriteStartObject("error");
            writer.WriteString("kind", kind);
            writer.WriteString("message", message);
            writer.WriteString("help", help);
            writer.WriteEndObject();
        });

    private static void WriteSummary(
        Utf8JsonWriter writer,
        int total,
        int succeeded,
        int failed,
        bool canceled)
    {
        writer.WriteStartObject("summary");
        writer.WriteNumber("total", total);
        writer.WriteNumber("succeeded", succeeded);
        writer.WriteNumber("failed", failed);
        writer.WriteBoolean("canceled", canceled);
        writer.WriteEndObject();
    }

    // Every structured run emits exactly one document and one trailing newline,
    // built completely before the first byte is written so a failure while
    // encoding cannot leave a truncated document on stdout.
    private static async Task WriteDocument(TextWriter output, Action<Utf8JsonWriter> writeProperties)
    {
        using MemoryStream buffer = new();
        using (Utf8JsonWriter writer = new(buffer, WriterOptions))
        {
            writer.WriteStartObject();
            writeProperties(writer);
            writer.WriteEndObject();
        }

        string document = Encoding.UTF8.GetString(buffer.GetBuffer(), 0, checked((int)buffer.Length));
        await output.WriteAsync(document + "\n").ConfigureAwait(false);
    }

    private static string HelpHint(CliCommand? command) =>
        command is { } known
            ? $"Run {CommandName} {FormatCommand(known)} --help"
            : $"Run {CommandName} --help";

    private static string FormatCommand(CliCommand command) => CommandLineParser.NameOf(command);

    private static string FormatFailureKind(WorkbookFailureKind failureKind) =>
        failureKind switch
        {
            WorkbookFailureKind.InvalidInput => "invalid-input",
            WorkbookFailureKind.MissingCachedValue => "missing-cached-value",
            WorkbookFailureKind.FormulaRangeCrossesBoundary => "formula-range-crosses-boundary",
            WorkbookFailureKind.InvalidWorkbook => "invalid-workbook",
            WorkbookFailureKind.FileAccess => "file-access",
            WorkbookFailureKind.Unexpected => "unexpected",
            WorkbookFailureKind.UnsupportedWorkbookContent => "unsupported-workbook-content",
            _ => throw new ArgumentOutOfRangeException(nameof(failureKind), failureKind, null),
        };

    private static string ReadVersion() => ReleaseVersion.ReadBuildVersion(typeof(CliApplication).Assembly);
}

/// <summary>One file's outcome as the JSON result reports it, whatever the command.</summary>
/// <param name="WriteChanges">Writes the command's change counts; null for a file that published nothing.</param>
internal sealed record FileReport(
    string InputPath,
    string? OutputPath,
    WorkbookFailureKind FailureKind,
    string? ErrorMessage,
    Action<Utf8JsonWriter>? WriteChanges,
    IReadOnlyList<string> Warnings)
{
    public bool Succeeded => FailureKind == WorkbookFailureKind.None;

    /// <summary>Gets the profiles of a workbook that was only listed; null for every other command and for a failed file.</summary>
    public IReadOnlyList<CleaningProfile>? Profiles { get; init; }
}

/// <summary>Cancellation that keeps the reports of files completed before it.</summary>
[SuppressMessage(
    "Design",
    "CA1032:Implement standard exception constructors",
    Justification = "Only the command runners create this result-carrying exception.")]
internal sealed class CommandCanceledException(IReadOnlyList<FileReport> completed, Exception innerException)
    : OperationCanceledException("The command was canceled.", innerException)
{
    public IReadOnlyList<FileReport> Completed { get; } = completed;
}
