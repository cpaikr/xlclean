namespace XlClean.Update;

using System.Globalization;

/// <summary>A file staged beside the installation and the installed path it replaces.</summary>
internal sealed record StagedFile(string StagedPath, string TargetPath);

/// <summary>
/// The installation folder of a running executable, and the file operations
/// that replace it. Every temporary file lives in that folder, so each move is
/// a same-volume rename.
/// </summary>
internal sealed class Installation
{
    private const string LockFile = ".xlclean-upgrade.lock";
    private const string NewPrefix = ".xlclean-new-";
    private const string OldPrefix = ".xlclean-old-";
    private const string DownloadPrefix = ".xlclean-download-";

    private readonly string processTag = Environment.ProcessId.ToString(CultureInfo.InvariantCulture);

    public Installation(string executablePath)
    {
        ExecutablePath = executablePath;
        Directory = Path.GetDirectoryName(executablePath)
            ?? throw new ArgumentException("The executable path has no folder.", nameof(executablePath));
    }

    public string ExecutablePath { get; }

    public string Directory { get; }

    public string DownloadPath => Path.Combine(Directory, DownloadPrefix + processTag);

    public string StagedPath(string name) => Path.Combine(Directory, NewPrefix + processTag + "-" + name);

    public string TargetPath(string name) => Path.Combine(Directory, name);

    /// <summary>Takes the per-installation upgrade lock, or reports that another upgrade holds it.</summary>
    public FileStream Lock() =>
        TryLock() ?? throw new UpdateException(
            UpdateErrorKind.Busy,
            "Another xlclean upgrade is running for this installation; the installation was not changed.",
            "Wait for it to finish, then retry.");

    /// <summary>Returns the held lock, or null when another process holds it.</summary>
    public FileStream? TryLock()
    {
        try
        {
            return new FileStream(
                Path.Combine(Directory, LockFile),
                FileMode.OpenOrCreate,
                FileAccess.ReadWrite,
                FileShare.None);
        }
        catch (IOException)
        {
            return null;
        }
        catch (UnauthorizedAccessException exception)
        {
            throw new UpdateException(
                UpdateErrorKind.UpgradeFailed,
                $"The installation folder {Directory} is not writable; the installation was not changed.",
                "Reinstall xlclean into a folder you can write to.",
                exception);
        }
    }

    /// <summary>Whether an earlier upgrade left files behind.</summary>
    public bool HasLeftovers()
    {
        try
        {
            return System.IO.Directory.EnumerateFiles(Directory, ".xlclean-*").Any(IsLeftover);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    /// <summary>
    /// Removes what earlier upgrades left behind. Call it only while holding
    /// the lock. An executable still running from its set-aside copy cannot be
    /// removed on Windows and stays until a later attempt.
    /// </summary>
    public void RemoveLeftovers()
    {
        IEnumerable<string> entries;
        try
        {
            entries = System.IO.Directory.EnumerateFiles(Directory, ".xlclean-*");
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return;
        }

        foreach (string path in entries.Where(IsLeftover))
        {
            TryDelete(path);
        }
    }

    /// <summary>
    /// Fails unless the staged file is physically in the same folder as the
    /// installed executable, so other programs will see the replacement.
    /// </summary>
    public void RequireVisible(string stagedPath)
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        bool visible;
        try
        {
            visible = string.Equals(
                Path.GetDirectoryName(PhysicalPath.Of(stagedPath)),
                Path.GetDirectoryName(PhysicalPath.Of(ExecutablePath)),
                StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            throw new UpdateException(
                UpdateErrorKind.UpgradeFailed,
                "Could not confirm where the new executable was written; the installation was not changed.",
                "Run the upgrade from an independently opened terminal.",
                exception);
        }

        if (!visible)
        {
            throw new UpdateException(
                UpdateErrorKind.UpgradeFailed,
                "Files written by this process are redirected to private storage that other programs do not see, so the replacement would not take effect; the installation was not changed.",
                "Run the upgrade from an independently opened terminal, not one started by a packaged desktop app.");
        }
    }

    /// <summary>
    /// Moves each staged file over its target, in order, keeping the previous
    /// file until all succeed. On failure it restores what it replaced and
    /// reports either that the installation is unchanged or the renames that
    /// remain.
    /// </summary>
    public void Replace(IReadOnlyList<StagedFile> files)
    {
        List<(StagedFile File, string? Backup)> replaced = [];
        foreach (StagedFile file in files)
        {
            string? backup = null;
            bool setAside = false;
            try
            {
                if (File.Exists(file.TargetPath))
                {
                    // Unique, so a copy an earlier upgrade left (still running,
                    // or from a reused process ID) is never taken for this one.
                    backup = Path.Combine(
                        Directory,
                        $"{OldPrefix}{processTag}-{Guid.NewGuid():N}-{Path.GetFileName(file.TargetPath)}");
                    SetAside(file.TargetPath, backup);
                    setAside = true;
                }

                File.Move(file.StagedPath, file.TargetPath, overwrite: true);
                replaced.Add((file, backup));
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                // A file set aside whose replacement failed is restored like the
                // others; a backup that failed to complete is discarded.
                if (setAside)
                {
                    replaced.Add((file, backup));
                }
                else if (backup is not null)
                {
                    TryDelete(backup);
                }

                throw Restore(replaced, $"Could not move the new {Path.GetFileName(file.TargetPath)} into place", exception);
            }
        }

        foreach ((_, string? backup) in replaced)
        {
            if (backup is not null)
            {
                // The running executable cannot be deleted on Windows; a later upgrade removes it.
                TryDelete(backup);
            }
        }
    }

    private static bool IsLeftover(string path)
    {
        string name = Path.GetFileName(path);
        return name.StartsWith(NewPrefix, StringComparison.Ordinal) ||
            name.StartsWith(OldPrefix, StringComparison.Ordinal) ||
            name.StartsWith(DownloadPrefix, StringComparison.Ordinal);
    }

    // Windows cannot overwrite a running executable but can rename it within
    // its volume. Elsewhere the copy keeps the installed path in place until
    // the atomic rename replaces it.
    private static void SetAside(string path, string backup)
    {
        if (OperatingSystem.IsWindows())
        {
            File.Move(path, backup);
        }
        else
        {
            File.Copy(path, backup);
        }
    }

    private static UpdateException Restore(
        List<(StagedFile File, string? Backup)> replaced,
        string cause,
        Exception exception)
    {
        List<string> remaining = [];
        for (int index = replaced.Count - 1; index >= 0; index--)
        {
            (StagedFile file, string? backup) = replaced[index];
            try
            {
                if (backup is null)
                {
                    File.Delete(file.TargetPath);
                }
                else
                {
                    File.Move(backup, file.TargetPath, overwrite: true);
                }
            }
            catch (Exception restoreException) when (restoreException is IOException or UnauthorizedAccessException)
            {
                remaining.Add(backup is null
                    ? $"delete {file.TargetPath}"
                    : $"rename {backup} to {Path.GetFileName(file.TargetPath)}");
            }
        }

        return remaining.Count == 0
            ? new UpdateException(
                UpdateErrorKind.UpgradeFailed,
                $"{cause}; the previous installation was restored.",
                "Close other programs that may use the installation folder, then retry.",
                exception)
            : new UpdateException(
                UpdateErrorKind.RecoveryRequired,
                $"{cause}, and the previous installation could not be fully restored.",
                $"To recover, {string.Join(" and ", remaining)}; or reinstall from the release.",
                exception);
    }

    public static void TryDelete(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            // Still in use or protected; the next upgrade tries again.
        }
    }
}
