namespace XlClean.Cli.Tests;

using System.Text.Json;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core;
using XlClean.Update;

[TestClass]
public sealed class UpgradeCommandTests
{
    private static readonly UpdateCheckResult NewerRelease = new(
        new ReleaseVersion(4, 2, 0),
        new ReleaseVersion(4, 3, 0),
        new Uri("https://github.com/cpaikr/xlclean/releases/tag/v4.3.0"),
        @"C:\tools\xlclean.exe");

    [TestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public async Task ReportsTheUpgradeAsOneDocument(bool checkOnly)
    {
        bool? requestedCheckOnly = null;
        (int exitCode, JsonElement root) = await Invoke(
            checkOnly ? ["upgrade", "--check"] : ["upgrade"],
            (check, _) =>
            {
                requestedCheckOnly = check;
                return Task.FromResult(NewerRelease);
            });

        Assert.AreEqual(CliApplication.SuccessExitCode, exitCode);
        Assert.AreEqual(checkOnly, requestedCheckOnly);
        Assert.IsTrue(root.GetProperty("ok").GetBoolean());
        Assert.AreEqual("upgrade", root.GetProperty("command").GetString());
        JsonElement upgrade = root.GetProperty("upgrade");
        Assert.AreEqual(checkOnly, upgrade.GetProperty("checkOnly").GetBoolean());
        Assert.AreEqual("4.2.0", upgrade.GetProperty("current").GetString());
        Assert.AreEqual("4.3.0", upgrade.GetProperty("latest").GetString());
        Assert.IsTrue(upgrade.GetProperty("updateAvailable").GetBoolean());
        Assert.AreEqual(!checkOnly, upgrade.GetProperty("updated").GetBoolean());
        Assert.AreEqual(@"C:\tools\xlclean.exe", upgrade.GetProperty("executable").GetString());
        Assert.AreEqual("https://github.com/cpaikr/xlclean/releases/tag/v4.3.0", upgrade.GetProperty("release").GetString());
        Assert.AreEqual(JsonValueKind.Null, root.GetProperty("error").ValueKind);
        Assert.IsFalse(root.TryGetProperty("files", out _));
    }

    [TestMethod]
    public async Task ReportsUpdateFailuresWithTheirKindAndHint()
    {
        (int exitCode, JsonElement root) = await Invoke(
            ["upgrade"],
            (_, _) => throw new UpdateException(UpdateErrorKind.RecoveryRequired, "Half done.", "Rename it back."));

        Assert.AreEqual(CliApplication.ConversionFailureExitCode, exitCode);
        Assert.IsFalse(root.GetProperty("ok").GetBoolean());
        Assert.AreEqual(JsonValueKind.Null, root.GetProperty("upgrade").ValueKind);
        JsonElement error = root.GetProperty("error");
        Assert.AreEqual("recovery-required", error.GetProperty("kind").GetString());
        Assert.AreEqual("Half done.", error.GetProperty("message").GetString());
        Assert.AreEqual("Rename it back.", error.GetProperty("help").GetString());
    }

    [TestMethod]
    public async Task ReportsCancellation()
    {
        using CancellationTokenSource cancellation = new();
        await cancellation.CancelAsync();

        (int exitCode, JsonElement root) = await Invoke(
            ["upgrade"],
            (_, token) => Task.FromCanceled<UpdateCheckResult>(token),
            cancellation.Token);

        Assert.AreEqual(CliApplication.CanceledExitCode, exitCode);
        Assert.AreEqual("canceled", root.GetProperty("error").GetProperty("kind").GetString());
    }

    [TestMethod]
    [DataRow("--check", "--check")]
    [DataRow("--output", "out")]
    [DataRow("book.xlsx", null)]
    [DataRow("--", "--check")]
    public async Task RejectsArgumentsOtherThanOneCheck(string first, string? second)
    {
        (int exitCode, JsonElement root) = await Invoke(
            second is null ? ["upgrade", first] : ["upgrade", first, second],
            (_, _) => throw new AssertFailedException("The upgrade ran despite a usage error."));

        Assert.AreEqual(CliApplication.UsageErrorExitCode, exitCode);
        Assert.AreEqual("usage", root.GetProperty("error").GetProperty("kind").GetString());
        Assert.AreEqual("Run xlclean upgrade --help", root.GetProperty("error").GetProperty("help").GetString());
        Assert.AreEqual(JsonValueKind.Null, root.GetProperty("upgrade").ValueKind);
    }

    [TestMethod]
    public async Task HelpDescribesTheCommandWithoutRunningIt()
    {
        using StringWriter output = new();
        int exitCode = await CliApplication.RunAsync(
            ["upgrade", "--help"],
            output,
            TextWriter.Null,
            new CommandEngines
            {
                Values = UnexpectedConversion,
                Styles = UnexpectedCleanup,
                Upgrade = (_, _) => throw new AssertFailedException("The upgrade ran for help."),
            },
            CancellationToken.None);

        Assert.AreEqual(CliApplication.SuccessExitCode, exitCode);
        StringAssert.StartsWith(output.ToString(), "Install the latest stable xlclean release");
        StringAssert.Contains(output.ToString(), "--check");
    }

    private static async Task<(int ExitCode, JsonElement Root)> Invoke(
        string[] arguments,
        UpgradeRunner upgrader,
        CancellationToken cancellationToken = default)
    {
        using StringWriter output = new();
        using StringWriter errors = new();
        int exitCode = await CliApplication.RunAsync(
            arguments,
            output,
            errors,
            new CommandEngines { Values = UnexpectedConversion, Styles = UnexpectedCleanup, Upgrade = upgrader },
            cancellationToken);

        Assert.AreEqual(string.Empty, errors.ToString());
        string text = output.ToString();
        Assert.EndsWith("\n", text);
        using JsonDocument document = JsonDocument.Parse(text);
        return (exitCode, document.RootElement.Clone());
    }

    private static Task<FormulaRemovalBatchResult> UnexpectedConversion(
        FormulaRemovalRequest request,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken) =>
        throw new AssertFailedException("Conversion was unexpectedly invoked.");

    private static Task<StyleCleanupBatchResult> UnexpectedCleanup(
        StyleCleanupRequest request,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken) =>
        throw new AssertFailedException("Style cleanup was unexpectedly invoked.");
}
