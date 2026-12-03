namespace XlClean.Update.Tests;

using System.Diagnostics;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;

[TestClass]
public sealed class SelfUpdaterTests : IDisposable
{
    private static readonly UpdateStage[] AllStages =
        [UpdateStage.Checking, UpdateStage.Downloading, UpdateStage.Verifying, UpdateStage.Installing];

    private string directory = string.Empty;
    private FakeReleaseHost host = null!;
    private FakeRelease installed = null!;
    private FakeRelease latest = null!;

    [TestInitialize]
    public void Initialize()
    {
        directory = Path.Combine(Path.GetTempPath(), "xlclean-update-tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        host = new FakeReleaseHost();
        installed = FakeRelease.Create("4.2.0");
        latest = FakeRelease.Create("4.3.0");
        host.Publish(installed, latest: false);
        host.Publish(latest, latest: true);
    }

    [TestCleanup]
    public void Cleanup() => Directory.Delete(directory, recursive: true);

    public void Dispose() => host?.Dispose();

    [TestMethod]
    public async Task CheckReportsNewerReleaseWithoutChangingFiles()
    {
        string executable = Install("cli", "win-x64");
        using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable);

        UpdateCheckResult result = await updater.CheckAsync(CancellationToken.None);

        Assert.IsTrue(result.UpdateAvailable);
        Assert.AreEqual("4.2.0", result.Current.ToString());
        Assert.AreEqual("4.3.0", result.Latest.ToString());
        Assert.AreEqual(new Uri(FakeReleaseHost.Origin, "releases/tag/v4.3.0"), result.ReleasePage);
        AssertFiles("xlclean.exe");
        Assert.IsFalse(host.Requests.Any(request => request.EndsWith(".zip", StringComparison.Ordinal)));
    }

    [TestMethod]
    public async Task UpgradeOfCurrentReleaseChangesNothing()
    {
        host.Publish(installed, latest: true);
        string executable = Install("cli", "win-x64");
        using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable);

        UpdateCheckResult result = await updater.UpgradeAsync(null, CancellationToken.None);

        Assert.IsFalse(result.UpdateAvailable);
        CollectionAssert.AreEqual(installed.Executables[("cli", "win-x64")], File.ReadAllBytes(executable));
        AssertFiles("xlclean.exe");
    }

    [TestMethod]
    [DataRow("win-x64", "xlclean.exe")]
    [DataRow("linux-x64", "xlclean")]
    public async Task CliUpgradeReplacesOnlyTheExecutable(string runtime, string name)
    {
        string executable = Install("cli", runtime);
        File.WriteAllText(Path.Combine(directory, ".xlclean-old-1-xlclean.exe"), "left by an earlier upgrade");
        List<UpdateStage> stages = [];
        using SelfUpdater updater = Updater(UpdateProduct.Cli, runtime, executable);

        UpdateCheckResult result = await updater.UpgradeAsync(
            new SynchronousProgress(progress => stages.Add(progress.Stage)),
            CancellationToken.None);

        Assert.IsTrue(result.UpdateAvailable);
        CollectionAssert.AreEqual(latest.Executables[("cli", runtime)], File.ReadAllBytes(executable));
        AssertFiles(name, ".xlclean-upgrade.lock");
        CollectionAssert.IsSubsetOf(AllStages, stages);
    }

    [TestMethod]
    public async Task GuiUpgradeReplacesTheExecutableAndItsLicenseFiles()
    {
        string executable = Install("gui", "win-x64");
        File.WriteAllText(Path.Combine(directory, "LICENSE.md"), "old license");
        File.WriteAllText(Path.Combine(directory, "THIRD-PARTY-NOTICES.txt"), "old notices");
        using SelfUpdater updater = Updater(UpdateProduct.Gui, "win-x64", executable);

        await updater.UpgradeAsync(null, CancellationToken.None);

        CollectionAssert.AreEqual(latest.Executables[("gui", "win-x64")], File.ReadAllBytes(executable));
        Assert.AreEqual(FakeRelease.License + " 4.3.0", File.ReadAllText(Path.Combine(directory, "LICENSE.md")));
        Assert.AreEqual(FakeRelease.Notices + " 4.3.0", File.ReadAllText(Path.Combine(directory, "THIRD-PARTY-NOTICES.txt")));
        AssertFiles("XlClean.exe", "LICENSE.md", "THIRD-PARTY-NOTICES.txt", ".xlclean-upgrade.lock");
    }

    [TestMethod]
    [OSCondition(OperatingSystems.Windows)]
    public async Task ReplacesAnExecutableThatIsRunning()
    {
        byte[] systemExecutable = File.ReadAllBytes(Path.Combine(Environment.SystemDirectory, "PING.EXE"));
        installed = FakeRelease.Create(
            "4.2.0",
            executableBytesFor: (product, runtime) => product == "cli" && runtime == "win-x64" ? systemExecutable : null);
        host.Publish(installed, latest: false);
        string executable = Install("cli", "win-x64");
        using Process running = Process.Start(new ProcessStartInfo(executable, "-n 30 127.0.0.1")
        {
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            UseShellExecute = false,
        })!;
        try
        {
            using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable);

            await updater.UpgradeAsync(null, CancellationToken.None);

            CollectionAssert.AreEqual(latest.Executables[("cli", "win-x64")], File.ReadAllBytes(executable));
            Assert.IsFalse(running.HasExited);
            // The running image was set aside and stays until it exits.
            Assert.IsTrue(Directory.EnumerateFiles(directory, ".xlclean-old-*").Any());
        }
        finally
        {
            running.Kill();
            await running.WaitForExitAsync();
        }

        // Windows may hold an exited process's image briefly, as the next
        // start of the app would find; cleanup succeeds once it is released.
        for (int attempt = 0; attempt < 100 && Directory.EnumerateFiles(directory, ".xlclean-old-*").Any(); attempt++)
        {
            SelfUpdater.RemoveLeftovers(executable);
            await Task.Delay(100);
        }

        AssertFiles("xlclean.exe", ".xlclean-upgrade.lock");
    }

    [TestMethod]
    public async Task FailedReplacementRestoresThePreviousInstallation()
    {
        string executable = Install("gui", "win-x64");
        // A folder where a license file belongs makes its replacement fail
        // after the executable was already replaced.
        Directory.CreateDirectory(Path.Combine(directory, "LICENSE.md"));
        using SelfUpdater updater = Updater(UpdateProduct.Gui, "win-x64", executable);

        UpdateException exception = await Assert.ThrowsExactlyAsync<UpdateException>(
            () => updater.UpgradeAsync(null, CancellationToken.None));

        Assert.AreEqual(UpdateErrorKind.UpgradeFailed, exception.Kind);
        StringAssert.Contains(exception.Message, "restored");
        CollectionAssert.AreEqual(installed.Executables[("gui", "win-x64")], File.ReadAllBytes(executable));
        Assert.IsFalse(File.Exists(Path.Combine(directory, "THIRD-PARTY-NOTICES.txt")));
        AssertFiles("XlClean.exe", "LICENSE.md", ".xlclean-upgrade.lock");
    }

    [TestMethod]
    public async Task ChecksumListThatDisagreesWithTheManifestStopsTheUpgrade()
    {
        latest.ReplaceChecksums(Encoding.UTF8.GetBytes(string.Concat(
            latest.Archives.Keys.Select(name => $"{new string('0', 64)}  {name}\n"))));
        host.Publish(latest, latest: true);

        await AssertUpgradeFailsUnchanged(UpdateErrorKind.VerificationFailed, "disagree");
    }

    [TestMethod]
    public async Task TamperedArchiveStopsTheUpgrade()
    {
        string archive = "xlclean-cli-4.3.0-win-x64.zip";
        byte[] tampered = [.. latest.Archives[archive]];
        tampered[^1] ^= 0xFF;
        host.Serve($"releases/download/v4.3.0/{archive}", tampered);

        await AssertUpgradeFailsUnchanged(UpdateErrorKind.VerificationFailed, "SHA-256");
    }

    [TestMethod]
    public async Task ArchiveWithUnexpectedEntriesStopsTheUpgrade()
    {
        host.Publish(FakeRelease.Create("4.3.0", extraEntry: true), latest: true);

        await AssertUpgradeFailsUnchanged(UpdateErrorKind.VerificationFailed, "exactly");
    }

    [TestMethod]
    public async Task ExecutableReportingTheWrongVersionStopsTheUpgrade()
    {
        await AssertUpgradeFailsUnchanged(
            UpdateErrorKind.VerificationFailed,
            "reported",
            (_, _) => Task.FromResult<string?>("xlclean 4.2.9"));
    }

    [TestMethod]
    public async Task MissingArchiveStopsTheUpgrade()
    {
        host.Remove("releases/download/v4.3.0/xlclean-cli-4.3.0-win-x64.zip");

        await AssertUpgradeFailsUnchanged(UpdateErrorKind.InvalidRelease, "has no");
    }

    [TestMethod]
    public async Task ConcurrentUpgradeIsRefused()
    {
        string executable = Install("cli", "win-x64");
        using FileStream held = new(
            Path.Combine(directory, ".xlclean-upgrade.lock"),
            FileMode.OpenOrCreate,
            FileAccess.ReadWrite,
            FileShare.None);
        using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable);

        UpdateException exception = await Assert.ThrowsExactlyAsync<UpdateException>(
            () => updater.UpgradeAsync(null, CancellationToken.None));

        Assert.AreEqual(UpdateErrorKind.Busy, exception.Kind);
        CollectionAssert.AreEqual(installed.Executables[("cli", "win-x64")], File.ReadAllBytes(executable));
    }

    [TestMethod]
    public async Task ModifiedExecutableIsNotUpgraded()
    {
        string executable = Install("cli", "win-x64");
        File.AppendAllText(executable, "patched");
        using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable);

        UpdateException exception = await Assert.ThrowsExactlyAsync<UpdateException>(
            () => updater.CheckAsync(CancellationToken.None));

        Assert.AreEqual(UpdateErrorKind.UnsupportedInstallation, exception.Kind);
        StringAssert.Contains(exception.Message, "not the published");
    }

    [TestMethod]
    public async Task ReleaseWithoutManifestCannotUpgradeItself()
    {
        host.Remove("releases/download/v4.2.0/xlclean-release.json");
        string executable = Install("cli", "win-x64");
        using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable);

        UpdateException exception = await Assert.ThrowsExactlyAsync<UpdateException>(
            () => updater.CheckAsync(CancellationToken.None));

        Assert.AreEqual(UpdateErrorKind.UnsupportedInstallation, exception.Kind);
        Assert.IsNotNull(exception.Hint);
    }

    [TestMethod]
    [DataRow("4.2.0-rc.1", "win-x64", "xlclean.exe")]
    [DataRow("4.2.0", "osx-arm64", "xlclean")]
    [DataRow("4.2.0", "win-x64", "dotnet.exe")]
    public async Task OnlyStandaloneReleaseExecutablesQualify(string version, string runtime, string name)
    {
        string executable = Path.Combine(directory, name);
        File.WriteAllText(executable, "anything");
        using SelfUpdater updater = new(
            new UpdateTarget(UpdateProduct.Cli, version, executable, runtime),
            host,
            FakeReleaseHost.Origin,
            ReportStagedVersion);

        UpdateException exception = await Assert.ThrowsExactlyAsync<UpdateException>(
            () => updater.CheckAsync(CancellationToken.None));

        Assert.AreEqual(UpdateErrorKind.UnsupportedInstallation, exception.Kind);
        Assert.IsEmpty(host.Requests);
    }

    [TestMethod]
    public void LeftoverCleanupKeepsTheInstallation()
    {
        string executable = Install("cli", "win-x64");
        File.WriteAllText(Path.Combine(directory, ".xlclean-new-7-xlclean.exe"), "staged");
        File.WriteAllText(Path.Combine(directory, ".xlclean-download-7"), "archive");
        File.WriteAllText(Path.Combine(directory, ".xlclean-install-x"), "installer stage");

        SelfUpdater.RemoveLeftovers(executable);

        AssertFiles("xlclean.exe", ".xlclean-install-x", ".xlclean-upgrade.lock");
    }

    [TestMethod]
    public void LeftoverCleanupWithoutLeftoversCreatesNothing()
    {
        string executable = Install("gui", "win-x64");

        SelfUpdater.RemoveLeftovers(executable);

        AssertFiles("XlClean.exe");
    }

    private async Task AssertUpgradeFailsUnchanged(
        UpdateErrorKind kind,
        string messageFragment,
        VersionProbe? probe = null)
    {
        string executable = Install("cli", "win-x64");
        using SelfUpdater updater = Updater(UpdateProduct.Cli, "win-x64", executable, probe);

        UpdateException exception = await Assert.ThrowsExactlyAsync<UpdateException>(
            () => updater.UpgradeAsync(null, CancellationToken.None));

        Assert.AreEqual(kind, exception.Kind);
        StringAssert.Contains(exception.Message, messageFragment);
        CollectionAssert.AreEqual(installed.Executables[("cli", "win-x64")], File.ReadAllBytes(executable));
        AssertFiles("xlclean.exe", ".xlclean-upgrade.lock");
    }

    private string Install(string product, string runtime)
    {
        string name = product == "gui" ? "XlClean.exe" : runtime == "win-x64" ? "xlclean.exe" : "xlclean";
        string path = Path.Combine(directory, name);
        File.WriteAllBytes(path, installed.Executables[(product, runtime)]);
        return path;
    }

    private SelfUpdater Updater(UpdateProduct product, string runtime, string executable, VersionProbe? probe = null) =>
        new(new UpdateTarget(product, "4.2.0", executable, runtime), host, FakeReleaseHost.Origin, probe ?? ReportStagedVersion);

    // The fake executables are text ending in their version.
    private static Task<string?> ReportStagedVersion(string path, CancellationToken cancellationToken) =>
        Task.FromResult<string?>("xlclean " + File.ReadAllText(path).Split(' ')[^1]);

    private void AssertFiles(params string[] expected) =>
        CollectionAssert.AreEquivalent(
            expected,
            Directory.EnumerateFileSystemEntries(directory).Select(path => Path.GetFileName(path)).ToArray());

    private sealed class SynchronousProgress(Action<UpdateProgress> report) : IProgress<UpdateProgress>
    {
        public void Report(UpdateProgress value) => report(value);
    }
}
