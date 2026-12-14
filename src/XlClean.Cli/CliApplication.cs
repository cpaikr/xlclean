namespace XlClean.Cli;

using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Security;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using XlClean.Core;
using XlClean.Core.Extract;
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

/// <summary>Checks for, or installs, the latest release over this executable.</summary>
internal delegate Task<UpdateCheckResult> UpgradeRunner(bool checkOnly, CancellationToken cancellationToken);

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
          values   Replace formulas with their last saved cached values.
          styles   Remove unused cell styles and formats, and merge identical formats.
          extract  Keep only the named worksheets; freeze formulas that read the rest.
          upgrade  Install the latest xlclean release over this executable.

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
                   help; null for a failed workbook), warnings.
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
        name; the cleaned workbook still exceeds Excel's format limit.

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
        removed sheets.

        The tool does not calculate formulas. Recalculate and save workbooks in
        Excel before use.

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
        RunAsync(
            arguments,
            standardOutput,
            standardError,
            FormulaRemovalEngine.ConvertAsync,
            StyleCleanupEngine.CleanAsync,
            cancellationToken);

    internal static Task<int> RunAsync(
        IReadOnlyList<string> arguments,
        TextWriter standardOutput,
        TextWriter standardError,
        FormulaRemovalConverter converter,
        CancellationToken cancellationToken) =>
        RunAsync(
            arguments,
            standardOutput,
            standardError,
            converter,
            StyleCleanupEngine.CleanAsync,
            cancellationToken);

    internal static Task<int> RunAsync(
        IReadOnlyList<string> arguments,
        TextWriter standardOutput,
        TextWriter standardError,
        FormulaRemovalConverter converter,
        StyleCleanupConverter styleCleaner,
        CancellationToken cancellationToken) =>
        RunAsync(
            arguments,
            standardOutput,
            standardError,
            converter,
            styleCleaner,
            RunUpgradeAsync,
            cancellationToken);

    internal static Task<int> RunAsync(
        IReadOnlyList<string> arguments,
        TextWriter standardOutput,
        TextWriter standardError,
        FormulaRemovalConverter converter,
        StyleCleanupConverter styleCleaner,
        UpgradeRunner upgrader,
        CancellationToken cancellationToken) =>
        RunAsync(
            arguments,
            standardOutput,
            standardError,
            converter,
            styleCleaner,
            SheetExtractionEngine.ExtractAsync,
            upgrader,
            cancellationToken);

    [SuppressMessage(
        "Design",
        "CA1031:Do not catch general exception types",
        Justification = "The process boundary reports unexpected failures without emitting unstable stack traces.")]
    internal static async Task<int> RunAsync(
        IReadOnlyList<string> arguments,
        TextWriter standardOutput,
        TextWriter standardError,
        FormulaRemovalConverter converter,
        StyleCleanupConverter styleCleaner,
        SheetExtractor extractor,
        UpgradeRunner upgrader,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(arguments);
        ArgumentNullException.ThrowIfNull(standardOutput);
        ArgumentNullException.ThrowIfNull(standardError);
        ArgumentNullException.ThrowIfNull(converter);
        ArgumentNullException.ThrowIfNull(styleCleaner);
        ArgumentNullException.ThrowIfNull(extractor);
        ArgumentNullException.ThrowIfNull(upgrader);

        CommandLineParseResult parseResult = CommandLineParser.Parse(arguments);
        if (parseResult.Kind == CommandLineParseKind.Help)
        {
            string help = parseResult.Command switch
            {
                null => RootHelpText,
                CliCommand.Values => ValuesHelpText,
                CliCommand.Styles => StylesHelpText,
                CliCommand.Extract => ExtractHelpText,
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
            return await RunUpgradeCommand(standardOutput, upgrader, parseResult.CheckOnly, cancellationToken)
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
                        options.OutputDirectory,
                        options.StartRow,
                        options.ExcludedSheetNamePatterns),
                    converter,
                    cancellationToken),
                CliCommand.Styles => RunStyles(
                    new StyleCleanupRequest(options.InputPaths, options.OutputDirectory),
                    styleCleaner,
                    cancellationToken),
                CliCommand.Extract => RunExtract(
                    new SheetExtractionRequest(options.InputPaths, options.OutputDirectory, options.SheetNames)
                    {
                        KeptRanges = options.KeptRanges,
                        KeepVbaProject = options.KeepVbaProject,
                    },
                    extractor,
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

    private static async Task<UpdateCheckResult> RunUpgradeAsync(bool checkOnly, CancellationToken cancellationToken)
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

    private static FileReport[] ToReports(FormulaRemovalBatchResult result) =>
        [.. result.Files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Succeeded
                ? writer =>
                {
                    writer.WriteNumber("removedFormulas", file.RemovedFormulaCount);
                    writer.WriteNumber("removedTableFormulaDefinitions", file.RemovedTableFormulaDefinitionCount);
                    writer.WriteNumber("processedSheets", file.ProcessedSheetCount);
                    writer.WriteNumber("excludedSheets", file.ExcludedSheetCount);
                }
                : null,
            file.Warnings))];

    private static FileReport[] ToReports(StyleCleanupBatchResult result) =>
        [.. result.Files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Changes is { } changes
                ? writer =>
                {
                    WriteBeforeAfter(writer, "cellStyles", changes.CellStylesBefore, changes.CellStylesAfter);
                    WriteBeforeAfter(writer, "cellFormats", changes.CellFormatsBefore, changes.CellFormatsAfter);
                    writer.WriteNumber("mergedCellFormats", changes.MergedCellFormats);
                }
                : null,
            file.Warnings))];

    private static FileReport[] ToReports(SheetExtractionBatchResult result) =>
        [.. result.Files.Select(file => new FileReport(
            file.InputPath,
            file.OutputPath,
            file.FailureKind,
            file.ErrorMessage,
            file.Changes is { } changes
                ? writer =>
                {
                    WriteNames(writer, "keptSheets", changes.KeptSheets);
                    WriteNames(writer, "removedSheets", changes.RemovedSheets);
                    writer.WriteNumber("frozenFormulas", changes.FrozenFormulas);
                    writer.WriteNumber("removedDefinedNames", changes.RemovedDefinedNames);
                    writer.WriteNumber("removedExternalLinks", changes.RemovedExternalLinks);
                    writer.WriteNumber("removedTableFormulaDefinitions", changes.RemovedTableFormulaDefinitions);
                    writer.WriteBoolean("removedVbaProject", changes.RemovedVbaProject);
                    writer.WriteStartArray("keptRanges");
                    foreach (SheetRange range in changes.KeptRanges)
                    {
                        writer.WriteStartObject();
                        writer.WriteString("sheet", range.Sheet);
                        writer.WriteString("range", range.Range.ToString());
                        writer.WriteEndObject();
                    }

                    writer.WriteEndArray();
                    writer.WriteNumber("removedCells", changes.RemovedCells);
                }
                : null,
            file.Warnings))];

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
                writer.WriteString("status", file.Succeeded ? "converted" : "failed");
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

                // A failed file published nothing, so it has no changes to report.
                if (file.WriteChanges is { } writeChanges)
                {
                    writer.WriteStartObject("changes");
                    writeChanges(writer);
                    writer.WriteEndObject();
                }
                else
                {
                    writer.WriteNull("changes");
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
/// <param name="WriteChanges">Writes the command's change counts; null for a failed file.</param>
internal sealed record FileReport(
    string InputPath,
    string? OutputPath,
    WorkbookFailureKind FailureKind,
    string? ErrorMessage,
    Action<Utf8JsonWriter>? WriteChanges,
    IReadOnlyList<string> Warnings)
{
    public bool Succeeded => FailureKind == WorkbookFailureKind.None;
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
