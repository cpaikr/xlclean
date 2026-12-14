namespace XlClean.Cli.Tests;

using System.Text.Json;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core;
using XlClean.Core.Extract;

[TestClass]
public sealed class ExtractCommandTests
{
    [TestMethod]
    public async Task RootHelpListsTheExtractCommand()
    {
        Invocation invocation = await Invoke(["--help"], UnexpectedExtraction);

        StringAssert.Contains(invocation.StandardOutput, "  extract  ");
    }

    [TestMethod]
    public async Task ExtractHelpDescribesTheCommand()
    {
        Invocation invocation = await Invoke(["extract", "--help"], UnexpectedExtraction);

        Assert.AreEqual(CliApplication.SuccessExitCode, invocation.ExitCode);
        StringAssert.Contains(
            invocation.StandardOutput,
            "xlclean extract --output <directory> (--sheet <name> | --range <sheet>!<area>)... [--keep-vba] <workbook>...");
        StringAssert.Contains(invocation.StandardOutput, "-s, --sheet <name>");
        StringAssert.Contains(invocation.StandardOutput, "    --range <sheet>!<area>");
        StringAssert.Contains(invocation.StandardOutput, "keptRanges");
        StringAssert.Contains(invocation.StandardOutput, "removedCells");
        StringAssert.Contains(invocation.StandardOutput, "    --keep-vba            Keep the VBA project unchanged");
        StringAssert.Contains(invocation.StandardOutput, "frozenFormulas");
        StringAssert.Contains(invocation.StandardOutput, "removedTableFormulaDefinitions");
        StringAssert.Contains(invocation.StandardOutput, "removedVbaProject");
        StringAssert.Contains(invocation.StandardOutput, "--sheet=<name>");
        StringAssert.Contains(invocation.StandardOutput, "unsupported-workbook-content");
        Assert.DoesNotContain("--start-row", invocation.StandardOutput);
        Assert.DoesNotContain("\r", invocation.StandardOutput);
        Assert.AreEqual(string.Empty, invocation.StandardError);
    }

    [TestMethod]
    [DataRow(new string[] { "extract", "--output", "out", "Book.xlsx" }, "At least one '--sheet' or '--range' option is required.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "--range", "data!A1:B2", "Book.xlsx" }, "Sheet 'data' was named more than once.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "Data!A1", "-s", "DATA", "Book.xlsx" }, "Sheet 'DATA' was named more than once.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "Data!A1", "--range=data!B2", "Book.xlsx" }, "Sheet 'data' was named more than once.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "A1:B2", "Book.xlsx" }, "Range 'A1:B2' must be written as <sheet>!<area>, such as Data!A1:F200.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "!A1", "Book.xlsx" }, "Range '!A1' must be written as <sheet>!<area>, such as Data!A1:F200.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "Data!$A$1", "Book.xlsx" }, "Range 'Data!$A$1' does not end in an area such as A1, A1:F200, A:C, or 1:10.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "Data!A0", "Book.xlsx" }, "Range 'Data!A0' does not end in an area such as A1, A1:F200, A:C, or 1:10.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "Data!", "Book.xlsx" }, "Range 'Data!' does not end in an area such as A1, A1:F200, A:C, or 1:10.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "Book.xlsx" }, "Range 'Book.xlsx' must be written as <sheet>!<area>, such as Data!A1:F200.")]
    [DataRow(new string[] { "extract", "-o", "out", "--range", "-s", "Data", "Book.xlsx" }, "Option '--range' requires a value.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "--sheet=data", "Book.xlsx" }, "Sheet 'data' was named more than once.")]
    [DataRow(new string[] { "extract", "-o", "out", "--sheet", "", "Book.xlsx" }, "Option '--sheet' requires a value.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s" }, "Option '-s' requires a value.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "--start-row", "2", "Book.xlsx" }, "Option '--start-row' applies only to 'xlclean values'.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "-x", "TF", "Book.xlsx" }, "Option '-x' applies only to 'xlclean values'.")]
    [DataRow(new string[] { "extract", "--sheet", "Data", "Book.xlsx" }, "Required option '--output' was not provided.")]
    [DataRow(new string[] { "extract", "--output", "out", "--sheet", "Data" }, "At least one input workbook is required.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "--keep-vba", "--keep-vba", "Book.xlsm" }, "Option '--keep-vba' was provided more than once.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "--keep-vba=yes", "Book.xlsm" }, "Option '--keep-vba' does not take a value.")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "--keep-vba=", "Book.xlsm" }, "Option '--keep-vba' does not take a value.")]
    public async Task MissingOrRepeatedSheetsAreUsageErrors(string[] arguments, string expectedMessage)
    {
        Invocation invocation = await Invoke(arguments, UnexpectedExtraction);

        Assert.AreEqual(CliApplication.UsageErrorExitCode, invocation.ExitCode);
        Assert.AreEqual(string.Empty, invocation.StandardError);
        using JsonDocument document = ParseSingleDocument(invocation.StandardOutput);
        JsonElement root = document.RootElement;
        Assert.AreEqual("extract", root.GetProperty("command").GetString());
        Assert.AreEqual(expectedMessage, root.GetProperty("error").GetProperty("message").GetString());
        Assert.AreEqual("Run xlclean extract --help", root.GetProperty("error").GetProperty("help").GetString());
    }

    [TestMethod]
    [DataRow(new string[] { "values", "-o", "out", "-s", "Data", "Book.xlsx" }, "values", "Option '-s' applies only to 'xlclean extract'.")]
    [DataRow(new string[] { "styles", "-o", "out", "--sheet=Data", "Book.xlsx" }, "styles", "Option '--sheet' applies only to 'xlclean extract'.")]
    [DataRow(new string[] { "values", "-o", "out", "--range", "Data!A1", "Book.xlsx" }, "values", "Option '--range' applies only to 'xlclean extract'.")]
    [DataRow(new string[] { "values", "-o", "out", "--keep-vba", "Book.xlsm" }, "values", "Option '--keep-vba' applies only to 'xlclean extract'.")]
    [DataRow(new string[] { "styles", "--keep-vba", "-o", "out", "Book.xlsm" }, "styles", "Option '--keep-vba' applies only to 'xlclean extract'.")]
    public async Task SheetOptionOnOtherCommandsIsAUsageError(string[] arguments, string command, string expectedMessage)
    {
        Invocation invocation = await Invoke(arguments, UnexpectedExtraction);

        Assert.AreEqual(CliApplication.UsageErrorExitCode, invocation.ExitCode);
        using JsonDocument document = ParseSingleDocument(invocation.StandardOutput);
        Assert.AreEqual(command, document.RootElement.GetProperty("command").GetString());
        Assert.AreEqual(expectedMessage, document.RootElement.GetProperty("error").GetProperty("message").GetString());
    }

    [TestMethod]
    public async Task BuildsTheRequestAndReportsChangesExactly()
    {
        SheetExtractionRequest? captured = null;
        SheetExtractionBatchResult result = new(
        [
            new SheetExtractionFileResult(
                "First.xlsx",
                "First_시트추출.xlsx",
                WorkbookFailureKind.None,
                null,
                new SheetExtractionChanges(["요약", "Data"], ["Notes"], 3, 2, 1, 4, RemovedVbaProject: true)
                {
                    KeptRanges = [new SheetRange("Data", CellArea.Parse("B2:C9"))],
                    RemovedCells = 17,
                },
                ["warning"]),
            new SheetExtractionFileResult(
                "Second.xlsm",
                null,
                WorkbookFailureKind.InvalidInput,
                "The workbook has no sheet named 'Data'.",
                null,
                []),
        ]);

        Invocation invocation = await Invoke(
            ["extract", "-o", "out", "-s", "요약", "--range=data!c9:b2", "First.xlsx", "--", "-s"],
            (request, progress, _) =>
            {
                captured = request;
                Assert.IsNull(progress);
                return Task.FromResult(result);
            });

        Assert.AreEqual(CliApplication.ConversionFailureExitCode, invocation.ExitCode);
        Assert.IsNotNull(captured);
        Assert.AreEqual(Path.GetFullPath("out"), captured.OutputDirectory);
        Assert.AreEqual("First.xlsx,-s", string.Join(',', captured.InputPaths));
        Assert.AreEqual("요약,data", string.Join(',', captured.SheetNames));
        Assert.AreEqual("data=B2:C9", string.Join(',', captured.KeptRanges.Select(range => $"{range.Key}={range.Value}")));
        Assert.IsFalse(captured.KeepVbaProject);
        Assert.AreEqual(
            "{\"ok\":false,\"version\":\"" + CliApplication.Version + "\",\"command\":\"extract\",\"files\":[" +
            "{\"input\":\"First.xlsx\",\"status\":\"converted\",\"output\":\"First_시트추출.xlsx\",\"failure\":null," +
            "\"changes\":{\"keptSheets\":[\"요약\",\"Data\"],\"removedSheets\":[\"Notes\"],\"frozenFormulas\":3," +
            "\"removedDefinedNames\":2,\"removedExternalLinks\":1,\"removedTableFormulaDefinitions\":4,\"removedVbaProject\":true," +
            "\"keptRanges\":[{\"sheet\":\"Data\",\"range\":\"B2:C9\"}],\"removedCells\":17},\"warnings\":[\"warning\"]}," +
            "{\"input\":\"Second.xlsm\",\"status\":\"failed\",\"output\":null," +
            "\"failure\":{\"kind\":\"invalid-input\",\"message\":\"The workbook has no sheet named 'Data'.\"}," +
            "\"changes\":null,\"warnings\":[]}]," +
            "\"summary\":{\"total\":2,\"succeeded\":1,\"failed\":1,\"canceled\":false},\"error\":null}\n",
            invocation.StandardOutput);
        Assert.AreEqual(string.Empty, invocation.StandardError);
    }

    [TestMethod]
    [DataRow(new string[] { "extract", "-o", "out", "--keep-vba", "-s", "Data", "Book.xlsm" }, DisplayName = "before workbooks")]
    [DataRow(new string[] { "extract", "-o", "out", "-s", "Data", "Book.xlsm", "--keep-vba" }, DisplayName = "after workbooks")]
    public async Task KeepVbaReachesTheRequest(string[] arguments)
    {
        SheetExtractionRequest? captured = null;

        Invocation invocation = await Invoke(arguments, (request, _, _) =>
        {
            captured = request;
            return Task.FromResult(new SheetExtractionBatchResult([]));
        });

        Assert.AreEqual(CliApplication.SuccessExitCode, invocation.ExitCode, invocation.StandardOutput);
        Assert.IsNotNull(captured);
        Assert.IsTrue(captured.KeepVbaProject);
        Assert.AreEqual("Book.xlsm", string.Join(',', captured.InputPaths));
    }

    [TestMethod]
    [DataRow("Q1!Data!A:C", "Q1!Data", "A1:C1048576", DisplayName = "split at the last '!'")]
    [DataRow("Data!3:7", "Data", "A3:XFD7", DisplayName = "whole rows")]
    [DataRow("'Data'!a1", "'Data'", "A1:A1", DisplayName = "quotes are part of the name")]
    public async Task RangeKeepsAndLimitsItsSheet(string range, string sheet, string area)
    {
        SheetExtractionRequest? captured = null;

        Invocation invocation = await Invoke(["extract", "-o", "out", "--range", range, "-s", "Other", "Book.xlsx"], (request, _, _) =>
        {
            captured = request;
            return Task.FromResult(new SheetExtractionBatchResult([]));
        });

        Assert.AreEqual(CliApplication.SuccessExitCode, invocation.ExitCode, invocation.StandardOutput);
        Assert.IsNotNull(captured);
        Assert.AreEqual($"{sheet},Other", string.Join(',', captured.SheetNames));
        Assert.AreEqual($"{sheet}={area}", string.Join(',', captured.KeptRanges.Select(pair => $"{pair.Key}={pair.Value}")));
    }

    [TestMethod]
    public async Task ChangesWithoutRangesReportEmptyRangeFields()
    {
        SheetExtractionBatchResult result = new(
        [
            new SheetExtractionFileResult(
                "First.xlsx",
                "First_시트추출.xlsx",
                WorkbookFailureKind.None,
                null,
                new SheetExtractionChanges(["Data"], [], 0, 0, 0, 0, RemovedVbaProject: false),
                []),
        ]);

        Invocation invocation = await Invoke(["extract", "-o", "out", "-s", "Data", "First.xlsx"], (_, _, _) => Task.FromResult(result));

        using JsonDocument document = ParseSingleDocument(invocation.StandardOutput);
        JsonElement changes = document.RootElement.GetProperty("files")[0].GetProperty("changes");
        Assert.AreEqual(0, changes.GetProperty("keptRanges").GetArrayLength());
        Assert.AreEqual(0, changes.GetProperty("removedCells").GetInt32());
    }

    [TestMethod]
    public async Task KeepVbaAfterTheSeparatorIsAWorkbookPath()
    {
        SheetExtractionRequest? captured = null;

        await Invoke(["extract", "-o", "out", "-s", "Data", "--", "--keep-vba"], (request, _, _) =>
        {
            captured = request;
            return Task.FromResult(new SheetExtractionBatchResult([]));
        });

        Assert.IsNotNull(captured);
        Assert.IsFalse(captured.KeepVbaProject);
        Assert.AreEqual("--keep-vba", string.Join(',', captured.InputPaths));
    }

    [TestMethod]
    public async Task CancellationReportsFilesCompletedBeforeIt()
    {
        using CancellationTokenSource cancellation = new();
        SheetExtractionBatchResult completed = new(
        [
            new SheetExtractionFileResult(
                "First.xlsx",
                "First_시트추출.xlsx",
                WorkbookFailureKind.None,
                null,
                new SheetExtractionChanges(["Data"], [], 0, 0, 0, 0, RemovedVbaProject: false),
                []),
        ]);

        Invocation invocation = await Invoke(
            ["extract", "--output", "out", "--sheet", "Data", "First.xlsx", "Second.xlsx"],
            (_, _, token) =>
            {
                cancellation.Cancel();
                throw new SheetExtractionCanceledException(completed, token);
            },
            cancellation.Token);

        Assert.AreEqual(CliApplication.CanceledExitCode, invocation.ExitCode);
        using JsonDocument document = ParseSingleDocument(invocation.StandardOutput);
        JsonElement root = document.RootElement;
        Assert.AreEqual("extract", root.GetProperty("command").GetString());
        Assert.AreEqual(1, root.GetProperty("files").GetArrayLength());

        Assert.AreEqual(
            0,
            root.GetProperty("files")[0].GetProperty("changes").GetProperty("removedTableFormulaDefinitions").GetInt32());
        Assert.IsTrue(root.GetProperty("summary").GetProperty("canceled").GetBoolean());
    }

    private static JsonDocument ParseSingleDocument(string standardOutput)
    {
        Assert.EndsWith("\n", standardOutput);
        string body = standardOutput[..^1];
        Assert.DoesNotContain("\n", body);
        return JsonDocument.Parse(body);
    }

    private static Task<SheetExtractionBatchResult> UnexpectedExtraction(
        SheetExtractionRequest request,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken) =>
        throw new AssertFailedException($"Extraction was unexpectedly invoked for '{request.InputPaths[0]}'.");

    private static Task<FormulaRemovalBatchResult> UnexpectedConversion(
        FormulaRemovalRequest request,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken) =>
        throw new AssertFailedException($"Conversion was unexpectedly invoked for '{request.InputPaths[0]}'.");

    private static Task<StyleCleanupBatchResult> UnexpectedCleanup(
        StyleCleanupRequest request,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken) =>
        throw new AssertFailedException($"Cleanup was unexpectedly invoked for '{request.InputPaths[0]}'.");

    private static Task<XlClean.Update.UpdateCheckResult> UnexpectedUpgrade(bool checkOnly, CancellationToken cancellationToken) =>
        throw new AssertFailedException("Upgrade was unexpectedly invoked.");

    private static async Task<Invocation> Invoke(
        IReadOnlyList<string> arguments,
        SheetExtractor extractor,
        CancellationToken cancellationToken = default)
    {
        using StringWriter standardOutput = new();
        using StringWriter standardError = new();
        int exitCode = await CliApplication.RunAsync(
            arguments,
            standardOutput,
            standardError,
            new CommandEngines
            {
                Values = UnexpectedConversion,
                Styles = UnexpectedCleanup,
                Extract = extractor,
                Upgrade = UnexpectedUpgrade,
            },
            cancellationToken);
        return new Invocation(exitCode, standardOutput.ToString(), standardError.ToString());
    }

    private sealed record Invocation(int ExitCode, string StandardOutput, string StandardError);
}
