namespace XlClean.Cli.Tests;

using System.Text.Json;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;

/// <summary>The command line and JSON of <c>xlclean run</c> and <c>xlclean profiles</c>.</summary>
[TestClass]
public sealed class ProfileCommandsTests
{
    [TestMethod]
    public async Task RootHelpListsBothCommands()
    {
        Invocation invocation = await Invoke(["--help"]);

        StringAssert.Contains(invocation.StandardOutput, "  run  ");
        StringAssert.Contains(invocation.StandardOutput, "  profiles  ");
    }

    [TestMethod]
    [DataRow("run", "xlclean run --profile <name> --output <directory> [--keep-metadata] <workbook>...", "client    extract   range       Data!A1:F200")]
    [DataRow("profiles", "xlclean profiles <workbook>...", "always null, because nothing is written")]
    public async Task HelpDescribesTheCommand(string command, string usage, string detail)
    {
        Invocation invocation = await Invoke([command, "--help"]);

        Assert.AreEqual(CliApplication.SuccessExitCode, invocation.ExitCode);
        StringAssert.Contains(invocation.StandardOutput, usage);
        StringAssert.Contains(invocation.StandardOutput, detail);
        StringAssert.Contains(invocation.StandardOutput, "invalid-input");
        Assert.DoesNotContain("\r", invocation.StandardOutput);
        Assert.AreEqual(string.Empty, invocation.StandardError);
    }

    [TestMethod]
    [DataRow(new string[] { "run", "--keep-metadata=yes" }, "Option '--keep-metadata' does not take a value.")]
    [DataRow(new string[] { "run", "--keep-metadata", "--keep-metadata" }, "Option '--keep-metadata' was provided more than once.")]
    [DataRow(new string[] { "extract", "--keep-metadata" }, "Option '--keep-metadata' applies only to 'xlclean run'.")]
    [DataRow(new string[] { "run", "-o", "out", "Book.xlsx" }, "Required option '--profile' was not provided.")]
    [DataRow(new string[] { "run", "--profile", "p", "Book.xlsx" }, "Required option '--output' was not provided.")]
    [DataRow(new string[] { "run", "--profile", "p", "-o", "out" }, "At least one input workbook is required.")]
    [DataRow(new string[] { "run", "-o", "out", "Book.xlsx", "--profile" }, "Option '--profile' requires a value.")]
    [DataRow(new string[] { "run", "--profile=", "-o", "out", "Book.xlsx" }, "Option '--profile' requires a value.")]
    [DataRow(new string[] { "run", "--profile", "p", "--profile", "q", "-o", "out", "Book.xlsx" }, "Option '--profile' was provided more than once.")]
    [DataRow(new string[] { "run", "--profile", "a b", "-o", "out", "Book.xlsx" }, "Profile name 'a b' may hold only letters, digits, '-', and '_'.")]
    [DataRow(new string[] { "run", "--profile", "../p", "-o", "out", "Book.xlsx" }, "Profile name '../p' may hold only letters, digits, '-', and '_'.")]
    [DataRow(new string[] { "run", "--profile", "p", "-o", "out", "-s", "Data", "Book.xlsx" }, "Option '-s' applies only to 'xlclean extract'.")]
    [DataRow(new string[] { "run", "--profile", "p", "-o", "out", "--start-row", "2", "Book.xlsx" }, "Option '--start-row' applies only to 'xlclean values'.")]
    [DataRow(new string[] { "run", "--profile", "p", "-o", "out", "--check", "Book.xlsx" }, "Unknown option '--check'.")]
    [DataRow(new string[] { "profiles" }, "At least one input workbook is required.")]
    [DataRow(new string[] { "profiles", "-o", "out", "Book.xlsx" }, "'xlclean profiles' takes no '-o' option.")]
    [DataRow(new string[] { "profiles", "--output=out", "Book.xlsx" }, "'xlclean profiles' takes no '--output' option.")]
    [DataRow(new string[] { "profiles", "--profile", "p", "Book.xlsx" }, "Option '--profile' applies only to 'xlclean run'.")]
    [DataRow(new string[] { "values", "--profile", "p", "-o", "out", "Book.xlsx" }, "Option '--profile' applies only to 'xlclean run'.")]
    public async Task MalformedArgumentsAreUsageErrors(string[] arguments, string expectedMessage)
    {
        Invocation invocation = await Invoke(arguments);

        Assert.AreEqual(CliApplication.UsageErrorExitCode, invocation.ExitCode);
        Assert.AreEqual(string.Empty, invocation.StandardError);
        using JsonDocument document = ParseSingleDocument(invocation.StandardOutput);
        JsonElement root = document.RootElement;
        Assert.AreEqual(arguments[0], root.GetProperty("command").GetString());
        Assert.AreEqual(expectedMessage, root.GetProperty("error").GetProperty("message").GetString());
        Assert.AreEqual($"Run xlclean {arguments[0]} --help", root.GetProperty("error").GetProperty("help").GetString());
    }

    [TestMethod]
    public async Task RunBuildsTheRequestAndReportsEachStepExactly()
    {
        ProfileRunRequest? captured = null;
        IReadOnlyList<ProfileFileResult<ProfileRunChanges>> results =
        [
            new(
                "First.xlsx",
                "First_고객.xlsx",
                WorkbookFailureKind.None,
                null,
                new ProfileRunChanges(
                    "고객",
                    new SheetExtractionChanges(["Data"], ["_xlclean"], 3, 2, 1, 4, RemovedVbaProject: true)
                    {
                        KeptRanges = [new SheetRange("Data", CellArea.Parse("B2:C9"))],
                        RemovedCells = 17,
                    },
                    new ProfileValuesChanges(5, 6, 1, 0),
                    new StyleCleanupChanges(9, 1, 40, 12, 3)) { RemovedMetadata = ["creator"] },
                ["warning"]),
            new(
                "Second.xlsb",
                "Second_고객.xlsb",
                WorkbookFailureKind.None,
                null,
                new ProfileRunChanges("고객", new SheetExtractionChanges([], [], 0, 0, 0, 0, RemovedVbaProject: false), null, null),
                []),
            new("Third.xlsx", null, WorkbookFailureKind.InvalidInput, "No profile.", null, []),
        ];

        Invocation invocation = await Invoke(
            ["run", "First.xlsx", "--profile=고객", "-o", "out", "--", "--profile"],
            new CommandEngines
            {
                Run = (request, progress, _) =>
                {
                    captured = request;
                    Assert.IsNull(progress);
                    return Task.FromResult(results);
                },
            });

        Assert.AreEqual(CliApplication.ConversionFailureExitCode, invocation.ExitCode);
        Assert.IsNotNull(captured);
        Assert.AreEqual("고객", captured.ProfileName);
        Assert.IsFalse(captured.KeepMetadata);
        Assert.AreEqual(Path.GetFullPath("out"), captured.OutputDirectory);
        Assert.AreEqual("First.xlsx,--profile", string.Join(',', captured.InputPaths));
        Assert.AreEqual(
            "{\"ok\":false,\"version\":\"" + CliApplication.Version + "\",\"command\":\"run\",\"files\":[" +
            "{\"input\":\"First.xlsx\",\"status\":\"converted\",\"output\":\"First_고객.xlsx\",\"failure\":null," +
            "\"changes\":{\"profile\":\"고객\"," +
            "\"extract\":{\"keptSheets\":[\"Data\"],\"removedSheets\":[\"_xlclean\"],\"frozenFormulas\":3," +
            "\"removedDefinedNames\":2,\"removedExternalLinks\":1,\"removedTableFormulaDefinitions\":4,\"removedVbaProject\":true," +
            "\"keptRanges\":[{\"sheet\":\"Data\",\"range\":\"B2:C9\"}],\"removedCells\":17}," +
            "\"values\":{\"removedFormulas\":5,\"removedTableFormulaDefinitions\":6,\"processedSheets\":1,\"excludedSheets\":0}," +
            "\"styles\":{\"cellStyles\":{\"before\":9,\"after\":1},\"cellFormats\":{\"before\":40,\"after\":12},\"mergedCellFormats\":3},\"removedMetadata\":[\"creator\"]}," +
            "\"warnings\":[\"warning\"]}," +
            "{\"input\":\"Second.xlsb\",\"status\":\"converted\",\"output\":\"Second_고객.xlsb\",\"failure\":null," +
            "\"changes\":{\"profile\":\"고객\"," +
            "\"extract\":{\"keptSheets\":[],\"removedSheets\":[],\"frozenFormulas\":0," +
            "\"removedDefinedNames\":0,\"removedExternalLinks\":0,\"removedTableFormulaDefinitions\":0,\"removedVbaProject\":false," +
            "\"keptRanges\":[],\"removedCells\":0}," +
            "\"values\":null,\"styles\":null,\"removedMetadata\":[]},\"warnings\":[]}," +
            "{\"input\":\"Third.xlsx\",\"status\":\"failed\",\"output\":null," +
            "\"failure\":{\"kind\":\"invalid-input\",\"message\":\"No profile.\"},\"changes\":null,\"warnings\":[]}]," +
            "\"summary\":{\"total\":3,\"succeeded\":2,\"failed\":1,\"canceled\":false},\"error\":null}\n",
            invocation.StandardOutput);
    }

    [TestMethod]
    public async Task ProfilesReportsEachProfileExactly()
    {
        ProfileListRequest? captured = null;
        IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>> results =
        [
            new(
                "First.xlsx",
                null,
                WorkbookFailureKind.None,
                null,
                [
                    new CleaningProfile(
                        "Client",
                        new ProfileExtractRules(["요약"], [new SheetRange("Data", CellArea.Parse("A:C"))], KeepVbaProject: true),
                        new ProfileValuesRules(2, ["TF"]),
                        CleansStyles: true),
                    new CleaningProfile("plain", new ProfileExtractRules([], [], KeepVbaProject: false), null, CleansStyles: false),
                ],
                []),
            new("Second.xlsx", null, WorkbookFailureKind.InvalidInput, "No sheet.", null, []),
        ];

        Invocation invocation = await Invoke(
            ["profiles", "First.xlsx", "Second.xlsx"],
            new CommandEngines
            {
                Profiles = (request, _, _) =>
                {
                    captured = request;
                    return Task.FromResult(results);
                },
            });

        Assert.AreEqual(CliApplication.ConversionFailureExitCode, invocation.ExitCode);
        Assert.AreEqual("First.xlsx,Second.xlsx", string.Join(',', captured!.InputPaths));
        Assert.AreEqual(
            "{\"ok\":false,\"version\":\"" + CliApplication.Version + "\",\"command\":\"profiles\",\"files\":[" +
            "{\"input\":\"First.xlsx\",\"status\":\"valid\",\"output\":null,\"failure\":null,\"changes\":null,\"profiles\":[" +
            "{\"name\":\"Client\"," +
            "\"extract\":{\"sheets\":[\"요약\"],\"ranges\":[{\"sheet\":\"Data\",\"range\":\"A1:C1048576\"}],\"keepVba\":true}," +
            "\"values\":{\"startRow\":2,\"exclude\":[\"TF\"]},\"styles\":{}}," +
            "{\"name\":\"plain\",\"extract\":{\"sheets\":[],\"ranges\":[],\"keepVba\":false},\"values\":null,\"styles\":null}]," +
            "\"warnings\":[]}," +
            "{\"input\":\"Second.xlsx\",\"status\":\"failed\",\"output\":null," +
            "\"failure\":{\"kind\":\"invalid-input\",\"message\":\"No sheet.\"},\"changes\":null,\"profiles\":null,\"warnings\":[]}]," +
            "\"summary\":{\"total\":2,\"succeeded\":1,\"failed\":1,\"canceled\":false},\"error\":null}\n",
            invocation.StandardOutput);
    }

    [TestMethod]
    public async Task CancellationReportsFilesCompletedBeforeIt()
    {
        using CancellationTokenSource runCancellation = new();
        Invocation run = await Invoke(
            ["run", "--profile", "p", "--keep-metadata", "-o", "out", "First.xlsx", "Second.xlsx"],
            new CommandEngines
            {
                Run = (request, _, token) =>
                {
                    Assert.IsTrue(request.KeepMetadata);
                    runCancellation.Cancel();
                    throw new ProfileBatchCanceledException<ProfileRunChanges>(
                        [new("First.xlsx", null, WorkbookFailureKind.FileAccess, "Locked.", null, [])],
                        token);
                },
            },
            runCancellation.Token);

        using CancellationTokenSource listCancellation = new();
        Invocation list = await Invoke(
            ["profiles", "First.xlsx", "Second.xlsx"],
            new CommandEngines
            {
                Profiles = (_, _, token) =>
                {
                    listCancellation.Cancel();
                    throw new ProfileBatchCanceledException<IReadOnlyList<CleaningProfile>>(
                        [new("First.xlsx", null, WorkbookFailureKind.None, null, [], [])],
                        token);
                },
            },
            listCancellation.Token);

        foreach ((Invocation invocation, string status) in new[] { (run, "failed"), (list, "valid") })
        {
            Assert.AreEqual(CliApplication.CanceledExitCode, invocation.ExitCode);
            using JsonDocument document = ParseSingleDocument(invocation.StandardOutput);
            JsonElement root = document.RootElement;
            Assert.AreEqual(1, root.GetProperty("files").GetArrayLength());
            Assert.AreEqual(status, root.GetProperty("files")[0].GetProperty("status").GetString());
            Assert.IsTrue(root.GetProperty("summary").GetProperty("canceled").GetBoolean());
        }
    }

    private static JsonDocument ParseSingleDocument(string standardOutput)
    {
        Assert.EndsWith("\n", standardOutput);
        string body = standardOutput[..^1];
        Assert.DoesNotContain("\n", body);
        return JsonDocument.Parse(body);
    }

    private static Task<Invocation> Invoke(string[] arguments) =>
        Invoke(arguments, new CommandEngines
        {
            Values = (_, _, _) => throw new AssertFailedException("Conversion was unexpectedly invoked."),
            Run = (_, _, _) => throw new AssertFailedException("A profile was unexpectedly run."),
            Profiles = (_, _, _) => throw new AssertFailedException("Profiles were unexpectedly listed."),
        });

    private static async Task<Invocation> Invoke(
        string[] arguments,
        CommandEngines engines,
        CancellationToken cancellationToken = default)
    {
        using StringWriter standardOutput = new();
        using StringWriter standardError = new();
        int exitCode = await CliApplication.RunAsync(arguments, standardOutput, standardError, engines, cancellationToken);
        return new Invocation(exitCode, standardOutput.ToString(), standardError.ToString());
    }

    private sealed record Invocation(int ExitCode, string StandardOutput, string StandardError);
}
