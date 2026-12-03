namespace XlClean.Update;

using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

/// <summary>The running executable an update check or upgrade applies to.</summary>
/// <param name="RunningVersion">The version this executable reports, such as "4.2.0".</param>
/// <param name="Runtime">The .NET runtime identifier the executable was published for.</param>
public sealed record UpdateTarget(UpdateProduct Product, string RunningVersion, string ExecutablePath, string Runtime)
{
    /// <summary>The executable of this process, as published for this platform.</summary>
    public static UpdateTarget ForCurrentProcess(UpdateProduct product, string runningVersion) =>
        new(
            product,
            runningVersion,
            Environment.ProcessPath ?? string.Empty,
            RuntimeInformation.RuntimeIdentifier);
}

/// <summary>What an update check found.</summary>
/// <param name="ExecutablePath">The installed executable, with links resolved.</param>
public sealed record UpdateCheckResult(
    ReleaseVersion Current,
    ReleaseVersion Latest,
    Uri ReleasePage,
    string ExecutablePath)
{
    public bool UpdateAvailable => Latest > Current;
}

public enum UpdateStage
{
    Checking,
    Downloading,
    Verifying,
    Installing,
}

/// <param name="BytesReceived">Archive bytes downloaded so far, while downloading.</param>
/// <param name="TotalBytes">The archive size when the host reports it.</param>
public sealed record UpdateProgress(UpdateStage Stage, long BytesReceived = 0, long? TotalBytes = null);

/// <summary>Runs an executable with <c>--version</c> and returns its trimmed output, or null if it failed.</summary>
internal delegate Task<string?> VersionProbe(string executablePath, CancellationToken cancellationToken);

/// <summary>
/// Checks for and installs the latest stable release over a standalone
/// installation. An installation qualifies only when its executable is
/// byte-for-byte the one its own release manifest lists, and a new executable
/// replaces it only after it matches the new release's manifest and
/// checksums and reports the release version.
/// </summary>
public sealed class SelfUpdater : IDisposable
{
    private const long MaximumArchiveBytes = 512L << 20;
    private const long MaximumEntryBytes = 512L << 20;
    private static readonly TimeSpan VersionProbeTimeout = TimeSpan.FromSeconds(60);

    private readonly UpdateTarget target;
    private readonly ReleaseSource source;
    private readonly VersionProbe probe;

    public SelfUpdater(UpdateTarget target)
        : this(target, handler: null, origin: null, probe: null)
    {
    }

    internal SelfUpdater(UpdateTarget target, HttpMessageHandler? handler, Uri? origin, VersionProbe? probe)
    {
        ArgumentNullException.ThrowIfNull(target);
        this.target = target;
        source = new ReleaseSource(handler, origin, $"xlclean/{target.RunningVersion}");
        this.probe = probe ?? RunVersionAsync;
    }

    public void Dispose() => source.Dispose();

    /// <summary>Reports the latest release without changing anything.</summary>
    public async Task<UpdateCheckResult> CheckAsync(CancellationToken cancellationToken)
    {
        (UpdateCheckResult result, _, _) = await InspectAsync(cancellationToken).ConfigureAwait(false);
        return result;
    }

    /// <summary>Installs the latest release when it is newer, and returns what was found.</summary>
    public async Task<UpdateCheckResult> UpgradeAsync(
        IProgress<UpdateProgress>? progress,
        CancellationToken cancellationToken)
    {
        progress?.Report(new UpdateProgress(UpdateStage.Checking));
        (UpdateCheckResult result, ReleaseAsset installed, ReleaseManifest latest) =
            await InspectAsync(cancellationToken).ConfigureAwait(false);
        if (!result.UpdateAvailable)
        {
            return result;
        }

        ReleaseAsset asset = latest.Find(target.Product, target.Runtime) ?? throw new UpdateException(
            UpdateErrorKind.InvalidRelease,
            $"xlclean {latest.Version} publishes no {ReleaseNames.ProductId(target.Product)} for {target.Runtime}.",
            $"See {result.ReleasePage}.");

        Installation installation = new(result.ExecutablePath);
        using FileStream upgradeLock = installation.Lock();

        // Another upgrade may have finished while this one waited.
        RequireInstalled(result.ExecutablePath, installed);
        installation.RemoveLeftovers();

        IReadOnlyList<StagedFile> staged = await DownloadAndStageAsync(installation, latest, asset, progress, cancellationToken)
            .ConfigureAwait(false);
        try
        {
            // The last point to stop: the replacement itself is not interrupted.
            cancellationToken.ThrowIfCancellationRequested();
            progress?.Report(new UpdateProgress(UpdateStage.Installing));
            installation.Replace(staged);
        }
        finally
        {
            foreach (StagedFile file in staged)
            {
                Installation.TryDelete(file.StagedPath);
            }
        }

        return result;
    }

    /// <summary>
    /// Removes files an earlier upgrade left beside this executable, unless an
    /// upgrade is running. Creates nothing when there is nothing to remove,
    /// and never fails.
    /// </summary>
    public static void RemoveLeftovers(string executablePath)
    {
        try
        {
            Installation installation = new(Path.GetFullPath(executablePath));
            if (!installation.HasLeftovers())
            {
                return;
            }

            using FileStream? held = installation.TryLock();
            if (held is not null)
            {
                installation.RemoveLeftovers();
            }
        }
        catch (Exception exception) when (exception is UpdateException or IOException or UnauthorizedAccessException or ArgumentException)
        {
            // Cleanup is opportunistic; the next upgrade retries it.
        }
    }

    private async Task<(UpdateCheckResult Result, ReleaseAsset Installed, ReleaseManifest Latest)> InspectAsync(
        CancellationToken cancellationToken)
    {
        if (!ReleaseVersion.TryParse(target.RunningVersion, out ReleaseVersion running))
        {
            throw Unsupported($"xlclean {target.RunningVersion} is not a stable release build, so no release can replace it.");
        }

        if (!ReleaseNames.IsPublished(target.Product, target.Runtime))
        {
            throw Unsupported($"No xlclean {ReleaseNames.ProductId(target.Product)} is published for {target.Runtime}.");
        }

        string executablePath = ResolveExecutable(target.ExecutablePath);
        string expectedName = ReleaseNames.ExecutableName(target.Product, target.Runtime);
        if (!string.Equals(Path.GetFileName(executablePath), expectedName, NameComparison))
        {
            throw Unsupported($"{executablePath} is not a standalone {expectedName}.");
        }

        string runningTag = ReleaseNames.Tag(running);
        ReleaseManifest installedManifest = await GetManifestAsync(
            source.Asset(runningTag, ReleaseNames.ManifestFile),
            $"release manifest of xlclean {running}",
            cancellationToken).ConfigureAwait(false)
            ?? throw Unsupported(
                $"xlclean {running} has no release manifest; releases before 4.2.0 cannot upgrade themselves.",
                "Install the latest release once as the README describes; later upgrades are automatic.");
        if (installedManifest.Version != running)
        {
            throw new UpdateException(
                UpdateErrorKind.InvalidRelease,
                $"The release manifest of xlclean {running} describes version {installedManifest.Version}.");
        }

        ReleaseAsset installed = installedManifest.Find(target.Product, target.Runtime)
            ?? throw Unsupported($"xlclean {running} published no {ReleaseNames.ProductId(target.Product)} for {target.Runtime}.");
        RequireInstalled(executablePath, installed);

        ReleaseManifest latest = await GetManifestAsync(source.LatestManifest, "latest release manifest", cancellationToken)
            .ConfigureAwait(false)
            ?? throw new UpdateException(
                UpdateErrorKind.InvalidRelease,
                "The latest xlclean release has no release manifest.",
                $"See {source.ReleasePage(runningTag)} and later releases.");
        return (new UpdateCheckResult(running, latest.Version, source.ReleasePage(latest.Tag), executablePath), installed, latest);
    }

    private async Task<IReadOnlyList<StagedFile>> DownloadAndStageAsync(
        Installation installation,
        ReleaseManifest latest,
        ReleaseAsset asset,
        IProgress<UpdateProgress>? progress,
        CancellationToken cancellationToken)
    {
        byte[] checksums = await source.GetSmallAsync(
            source.Asset(latest.Tag, ReleaseNames.ChecksumsFile),
            ReleaseManifest.MaximumBytes,
            "release checksum list",
            cancellationToken).ConfigureAwait(false)
            ?? throw new UpdateException(UpdateErrorKind.InvalidRelease, $"xlclean {latest.Version} has no {ReleaseNames.ChecksumsFile}.");
        if (Sha256.FindInList(Encoding.UTF8.GetString(checksums), asset.Archive) != asset.ArchiveSha256)
        {
            throw new UpdateException(
                UpdateErrorKind.VerificationFailed,
                $"The release manifest and {ReleaseNames.ChecksumsFile} of xlclean {latest.Version} disagree about {asset.Archive}; the installation was not changed.");
        }

        // The GUI folder carries the license files beside the executable; the
        // CLI installers install only the executable.
        List<string> installedNames = [asset.Executable];
        if (target.Product == UpdateProduct.Gui)
        {
            installedNames.AddRange([ReleaseNames.LicenseFile, ReleaseNames.NoticesFile]);
        }

        Dictionary<string, string> destinations = new(StringComparer.Ordinal)
        {
            [asset.Executable] = installation.StagedPath(asset.Executable),
            [ReleaseNames.LicenseFile] = installation.StagedPath(ReleaseNames.LicenseFile),
            [ReleaseNames.NoticesFile] = installation.StagedPath(ReleaseNames.NoticesFile),
        };

        string archivePath = installation.DownloadPath;
        bool staged = false;
        try
        {
            progress?.Report(new UpdateProgress(UpdateStage.Downloading));
            string? archiveSha256 = await source.DownloadAsync(
                source.Asset(latest.Tag, asset.Archive),
                archivePath,
                MaximumArchiveBytes,
                "release archive",
                progress,
                cancellationToken).ConfigureAwait(false)
                ?? throw new UpdateException(UpdateErrorKind.InvalidRelease, $"xlclean {latest.Version} has no {asset.Archive}.");

            progress?.Report(new UpdateProgress(UpdateStage.Verifying));
            if (archiveSha256 != asset.ArchiveSha256)
            {
                throw new UpdateException(
                    UpdateErrorKind.VerificationFailed,
                    $"The downloaded {asset.Archive} does not match its published SHA-256; the installation was not changed.",
                    "Retry; if it fails again, report it.");
            }

            ReleaseArchive.Extract(archivePath, ReleaseNames.IsWindows(asset.Runtime), destinations, MaximumEntryBytes);
            string stagedExecutable = destinations[asset.Executable];
            if (Sha256.OfFile(stagedExecutable) != asset.ExecutableSha256)
            {
                throw new UpdateException(
                    UpdateErrorKind.VerificationFailed,
                    $"The executable in {asset.Archive} does not match its published SHA-256; the installation was not changed.");
            }

            if (!OperatingSystem.IsWindows())
            {
                // The archive is built on Windows, which records no executable bit.
                File.SetUnixFileMode(
                    stagedExecutable,
                    UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute |
                    UnixFileMode.GroupRead | UnixFileMode.GroupExecute |
                    UnixFileMode.OtherRead | UnixFileMode.OtherExecute);
            }

            installation.RequireVisible(stagedExecutable);
            await RequireVersionAsync(stagedExecutable, latest.Version, cancellationToken).ConfigureAwait(false);
            staged = true;
            return [.. installedNames.Select(name => new StagedFile(destinations[name], installation.TargetPath(name)))];
        }
        finally
        {
            Installation.TryDelete(archivePath);
            foreach (string path in destinations.Values)
            {
                // Files the replacement does not use, and every file when staging failed.
                if (!staged || !installedNames.Any(name => destinations[name] == path))
                {
                    Installation.TryDelete(path);
                }
            }
        }
    }

    private async Task RequireVersionAsync(string executablePath, ReleaseVersion version, CancellationToken cancellationToken)
    {
        string expected = $"xlclean {version}";
        string? reported = await probe(executablePath, cancellationToken).ConfigureAwait(false);
        if (reported != expected)
        {
            throw new UpdateException(
                UpdateErrorKind.VerificationFailed,
                reported is null
                    ? $"The new executable could not run to report '{expected}'; the installation was not changed."
                    : $"The new executable reported '{reported}' instead of '{expected}'; the installation was not changed.");
        }
    }

    private async Task<ReleaseManifest?> GetManifestAsync(Uri uri, string label, CancellationToken cancellationToken)
    {
        byte[]? body = await source.GetSmallAsync(uri, ReleaseManifest.MaximumBytes, label, cancellationToken)
            .ConfigureAwait(false);
        return body is null ? null : ReleaseManifest.Parse(body, label);
    }

    private static void RequireInstalled(string executablePath, ReleaseAsset installed)
    {
        string digest;
        try
        {
            digest = Sha256.OfFile(executablePath);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            throw Unsupported($"{executablePath} cannot be read: {exception.Message}");
        }

        if (digest != installed.ExecutableSha256)
        {
            throw Unsupported(
                $"{executablePath} is not the published {installed.Executable} of {installed.Archive}, so it is not upgraded.",
                "Reinstall from the release as the README describes.");
        }
    }

    private static string ResolveExecutable(string path)
    {
        if (string.IsNullOrEmpty(path))
        {
            throw Unsupported("The path of the running executable is unknown.");
        }

        string fullPath = Path.GetFullPath(path);
        return File.ResolveLinkTarget(fullPath, returnFinalTarget: true)?.FullName ?? fullPath;
    }

    private static StringComparison NameComparison =>
        OperatingSystem.IsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

    private static UpdateException Unsupported(string message, string? hint = null) =>
        new(UpdateErrorKind.UnsupportedInstallation, message, hint);

    private static async Task<string?> RunVersionAsync(string executablePath, CancellationToken cancellationToken)
    {
        ProcessStartInfo startInfo = new(executablePath, "--version")
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            RedirectStandardInput = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        Process? started;
        try
        {
            started = Process.Start(startInfo);
        }
        catch (System.ComponentModel.Win32Exception)
        {
            // Blocked by policy or a non-executable mount: it cannot be verified.
            return null;
        }

        using Process? process = started;
        if (process is null)
        {
            return null;
        }

        using CancellationTokenSource timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(VersionProbeTimeout);
        try
        {
            process.StandardInput.Close();
            Task<string> output = process.StandardOutput.ReadToEndAsync(timeout.Token);
            Task<string> errors = process.StandardError.ReadToEndAsync(timeout.Token);
            await process.WaitForExitAsync(timeout.Token).ConfigureAwait(false);
            string reported = await output.ConfigureAwait(false);
            _ = await errors.ConfigureAwait(false);
            return process.ExitCode == 0 ? reported.Trim() : null;
        }
        catch (OperationCanceledException)
        {
            try
            {
                process.Kill(entireProcessTree: true);
            }
            catch (InvalidOperationException)
            {
                // It exited on its own in the meantime.
            }

            cancellationToken.ThrowIfCancellationRequested();
            return null;
        }
    }
}
