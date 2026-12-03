namespace XlClean.Update.Tests;

using System.Formats.Tar;
using System.IO.Compression;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

/// <summary>An in-memory release host serving manifests, checksums, and archives.</summary>
internal sealed class FakeReleaseHost : HttpMessageHandler
{
    public static readonly Uri Origin = new("https://example.test/cpaikr/xlclean/");

    private readonly Dictionary<string, byte[]> assets = new(StringComparer.Ordinal);

    public List<string> Requests { get; } = [];

    public void Serve(string relativePath, byte[] body) => assets[new Uri(Origin, relativePath).AbsoluteUri] = body;

    public void Remove(string relativePath) => assets.Remove(new Uri(Origin, relativePath).AbsoluteUri);

    /// <summary>Publishes a release and, when <paramref name="latest"/>, makes it the latest.</summary>
    public void Publish(FakeRelease release, bool latest)
    {
        string tag = "v" + release.Version;
        Serve($"releases/download/{tag}/xlclean-release.json", release.Manifest);
        Serve($"releases/download/{tag}/SHA256SUMS.txt", release.Checksums);
        foreach ((string name, byte[] archive) in release.Archives)
        {
            Serve($"releases/download/{tag}/{name}", archive);
        }

        if (latest)
        {
            Serve("releases/latest/download/xlclean-release.json", release.Manifest);
        }
    }

    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        string uri = request.RequestUri!.AbsoluteUri;
        Requests.Add(uri);
        HttpResponseMessage response = assets.TryGetValue(uri, out byte[]? body)
            ? new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(body) }
            : new HttpResponseMessage(HttpStatusCode.NotFound);
        return Task.FromResult(response);
    }
}

/// <summary>A release whose executables are distinct byte strings.</summary>
internal sealed class FakeRelease
{
    public const string License = "license text";
    public const string Notices = "notices text";

    private FakeRelease(string version)
    {
        Version = version;
    }

    public string Version { get; }

    public byte[] Manifest { get; private set; } = [];

    public byte[] Checksums { get; private set; } = [];

    public Dictionary<string, byte[]> Archives { get; } = new(StringComparer.Ordinal);

    public Dictionary<(string Product, string Runtime), byte[]> Executables { get; } = [];

    /// <param name="extraEntry">Adds an unexpected file to every archive.</param>
    /// <param name="executableBytesFor">Real executable bytes for a product and runtime, or null for text.</param>
    public static FakeRelease Create(
        string version,
        bool extraEntry = false,
        Func<string, string, byte[]?>? executableBytesFor = null)
    {
        FakeRelease release = new(version);
        List<object> assets = [];
        foreach ((string product, string runtime) in new[] { ("cli", "win-x64"), ("cli", "linux-x64"), ("gui", "win-x64") })
        {
            string executable = product == "gui" ? "XlClean.exe" : runtime == "win-x64" ? "xlclean.exe" : "xlclean";
            byte[] executableBytes = executableBytesFor?.Invoke(product, runtime)
                ?? Encoding.UTF8.GetBytes($"{product} {runtime} executable {version}");
            Dictionary<string, byte[]> entries = new(StringComparer.Ordinal)
            {
                [executable] = executableBytes,
                ["LICENSE.md"] = Encoding.UTF8.GetBytes(License + " " + version),
                ["THIRD-PARTY-NOTICES.txt"] = Encoding.UTF8.GetBytes(Notices + " " + version),
            };
            if (extraEntry)
            {
                entries["README.txt"] = [1, 2, 3];
            }

            bool zip = runtime == "win-x64";
            string archive = $"xlclean-{product}-{version}-{runtime}.{(zip ? "zip" : "tar.gz")}";
            byte[] archiveBytes = zip ? Zip(entries) : TarGz(entries);
            release.Archives[archive] = archiveBytes;
            release.Executables[(product, runtime)] = executableBytes;
            assets.Add(new
            {
                product,
                runtime,
                archive,
                archiveSha256 = Hash(archiveBytes),
                executable,
                executableSha256 = Hash(executableBytes),
            });
        }

        release.Manifest = JsonSerializer.SerializeToUtf8Bytes(new
        {
            schemaVersion = 1,
            version,
            tag = "v" + version,
            assets,
        });
        release.Checksums = Encoding.UTF8.GetBytes(string.Concat(
            release.Archives.Select(pair => $"{Hash(pair.Value)}  {pair.Key}\r\n")));
        return release;
    }

    public static string Hash(byte[] bytes) => Convert.ToHexStringLower(SHA256.HashData(bytes));

    public void ReplaceChecksums(byte[] checksums) => Checksums = checksums;

    private static byte[] Zip(Dictionary<string, byte[]> entries)
    {
        using MemoryStream buffer = new();
        using (ZipArchive archive = new(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach ((string name, byte[] bytes) in entries)
            {
                using Stream entry = archive.CreateEntry(name).Open();
                entry.Write(bytes);
            }
        }

        return buffer.ToArray();
    }

    private static byte[] TarGz(Dictionary<string, byte[]> entries)
    {
        using MemoryStream buffer = new();
        using (GZipStream gzip = new(buffer, CompressionLevel.Fastest, leaveOpen: true))
        using (TarWriter writer = new(gzip, TarEntryFormat.Pax, leaveOpen: true))
        {
            foreach ((string name, byte[] bytes) in entries)
            {
                PaxTarEntry entry = new(TarEntryType.RegularFile, name) { DataStream = new MemoryStream(bytes) };
                writer.WriteEntry(entry);
            }
        }

        return buffer.ToArray();
    }
}
