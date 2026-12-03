namespace XlClean.Update;

using System.Formats.Tar;
using System.IO.Compression;

/// <summary>Extracts a release archive that holds exactly the expected regular files.</summary>
internal static class ReleaseArchive
{
    /// <summary>
    /// Writes each archive entry to the new file its name maps to. Fails, after
    /// removing anything it wrote, unless the archive holds exactly these
    /// entries as regular files within the size bound.
    /// </summary>
    public static void Extract(
        string archivePath,
        bool isZip,
        IReadOnlyDictionary<string, string> destinations,
        long maximumEntryBytes)
    {
        HashSet<string> written = new(StringComparer.Ordinal);
        try
        {
            if (isZip)
            {
                ExtractZip(archivePath, destinations, maximumEntryBytes, written);
            }
            else
            {
                ExtractTarGz(archivePath, destinations, maximumEntryBytes, written);
            }

            if (written.Count != destinations.Count)
            {
                throw Unexpected(destinations);
            }
        }
        catch (Exception exception) when (exception is InvalidDataException or IOException)
        {
            RemoveWritten(destinations, written);
            throw new UpdateException(
                UpdateErrorKind.VerificationFailed,
                "The release archive could not be read; the installation was not changed.",
                innerException: exception);
        }
        catch
        {
            RemoveWritten(destinations, written);
            throw;
        }
    }

    private static void ExtractZip(
        string archivePath,
        IReadOnlyDictionary<string, string> destinations,
        long maximumEntryBytes,
        HashSet<string> written)
    {
        using ZipArchive archive = ZipFile.OpenRead(archivePath);
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            if (!destinations.TryGetValue(entry.FullName, out string? destination) ||
                written.Contains(entry.FullName) ||
                entry.Length > maximumEntryBytes)
            {
                throw Unexpected(destinations);
            }

            // Recorded first so a partly written file is removed on failure.
            written.Add(entry.FullName);
            using Stream source = entry.Open();
            WriteEntry(source, destination, maximumEntryBytes, destinations);
        }
    }

    private static void ExtractTarGz(
        string archivePath,
        IReadOnlyDictionary<string, string> destinations,
        long maximumEntryBytes,
        HashSet<string> written)
    {
        using FileStream file = File.OpenRead(archivePath);
        using GZipStream gzip = new(file, CompressionMode.Decompress);
        using TarReader reader = new(gzip);
        while (reader.GetNextEntry() is { } entry)
        {
            // Global extended attributes describe the archive, not a file.
            if (entry.EntryType == TarEntryType.GlobalExtendedAttributes)
            {
                continue;
            }

            if (entry.EntryType is not (TarEntryType.RegularFile or TarEntryType.V7RegularFile) ||
                !destinations.TryGetValue(entry.Name, out string? destination) ||
                written.Contains(entry.Name) ||
                entry.Length > maximumEntryBytes ||
                entry.DataStream is null)
            {
                throw Unexpected(destinations);
            }

            written.Add(entry.Name);
            WriteEntry(entry.DataStream, destination, maximumEntryBytes, destinations);
        }
    }

    private static void WriteEntry(
        Stream source,
        string destination,
        long maximumEntryBytes,
        IReadOnlyDictionary<string, string> destinations)
    {
        using FileStream target = new(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        byte[] buffer = new byte[81920];
        long copied = 0;
        int read;
        while ((read = source.Read(buffer)) > 0)
        {
            copied += read;
            if (copied > maximumEntryBytes)
            {
                throw Unexpected(destinations);
            }

            target.Write(buffer, 0, read);
        }

        target.Flush(flushToDisk: true);
    }

    private static void RemoveWritten(IReadOnlyDictionary<string, string> destinations, HashSet<string> written)
    {
        foreach (string name in written)
        {
            File.Delete(destinations[name]);
        }
    }

    private static UpdateException Unexpected(IReadOnlyDictionary<string, string> destinations) =>
        new(
            UpdateErrorKind.VerificationFailed,
            $"The release archive must hold exactly {string.Join(", ", destinations.Keys.Order(StringComparer.Ordinal))} as regular files; the installation was not changed.");
}
