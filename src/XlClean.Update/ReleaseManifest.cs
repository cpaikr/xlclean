namespace XlClean.Update;

using System.Text.Json;

/// <summary>The kind of standalone executable an installation holds.</summary>
public enum UpdateProduct
{
    /// <summary>The command-line executable, installed alone by the release installers.</summary>
    Cli,

    /// <summary>The Windows desktop app, extracted with its license files beside it.</summary>
    Gui,
}

/// <summary>Release naming shared by <c>scripts/publish.ps1</c> and the updater.</summary>
internal static class ReleaseNames
{
    public const string ManifestFile = "xlclean-release.json";
    public const string ChecksumsFile = "SHA256SUMS.txt";
    public const string LicenseFile = "LICENSE.md";
    public const string NoticesFile = "THIRD-PARTY-NOTICES.txt";

    public static string ProductId(UpdateProduct product) =>
        product switch
        {
            UpdateProduct.Cli => "cli",
            UpdateProduct.Gui => "gui",
            _ => throw new ArgumentOutOfRangeException(nameof(product), product, null),
        };

    /// <summary>Whether a release publishes this product for this runtime.</summary>
    public static bool IsPublished(UpdateProduct product, string runtime) =>
        runtime == "win-x64" || (product == UpdateProduct.Cli && runtime == "linux-x64");

    public static string ExecutableName(UpdateProduct product, string runtime) =>
        product switch
        {
            UpdateProduct.Gui => "XlClean.exe",
            _ => IsWindows(runtime) ? "xlclean.exe" : "xlclean",
        };

    public static string ArchiveName(UpdateProduct product, ReleaseVersion version, string runtime) =>
        $"xlclean-{ProductId(product)}-{version}-{runtime}.{(IsWindows(runtime) ? "zip" : "tar.gz")}";

    public static string Tag(ReleaseVersion version) => $"v{version}";

    public static bool IsWindows(string runtime) => runtime.StartsWith("win-", StringComparison.Ordinal);
}

/// <summary>One archive of a release and the executable inside it.</summary>
internal sealed record ReleaseAsset(
    UpdateProduct Product,
    string Runtime,
    string Archive,
    string ArchiveSha256,
    string Executable,
    string ExecutableSha256);

/// <summary>
/// The <c>xlclean-release.json</c> asset of a release. Parsing rejects anything
/// that does not name its own archives consistently, so later steps can trust
/// every name and digest it returns.
/// </summary>
internal sealed record ReleaseManifest(ReleaseVersion Version, string Tag, IReadOnlyList<ReleaseAsset> Assets)
{
    public const int MaximumBytes = 64 << 10;

    public static ReleaseManifest Parse(ReadOnlySpan<byte> json, string source)
    {
        try
        {
            using JsonDocument document = JsonDocument.Parse(json.ToArray());
            JsonElement root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object ||
                !root.TryGetProperty("schemaVersion", out JsonElement schema) ||
                schema.ValueKind != JsonValueKind.Number ||
                !schema.TryGetInt32(out int schemaVersion) ||
                schemaVersion != 1)
            {
                throw Invalid(source, "it is not a schema version 1 release manifest");
            }

            if (!ReleaseVersion.TryParse(ReadString(root, "version"), out ReleaseVersion version) ||
                ReadString(root, "tag") != ReleaseNames.Tag(version))
            {
                throw Invalid(source, "it does not name a stable v<version> release");
            }

            if (!root.TryGetProperty("assets", out JsonElement assetsElement) ||
                assetsElement.ValueKind != JsonValueKind.Array)
            {
                throw Invalid(source, "it has no asset list");
            }

            List<ReleaseAsset> assets = [];
            foreach (JsonElement element in assetsElement.EnumerateArray())
            {
                ReleaseAsset asset = ParseAsset(element, version, source);
                if (assets.Any(existing => existing.Product == asset.Product && existing.Runtime == asset.Runtime))
                {
                    throw Invalid(source, $"it lists {asset.Archive} twice");
                }

                assets.Add(asset);
            }

            return new ReleaseManifest(version, ReleaseNames.Tag(version), assets);
        }
        catch (JsonException exception)
        {
            throw new UpdateException(
                UpdateErrorKind.InvalidRelease,
                $"The {source} is not valid JSON.",
                innerException: exception);
        }
    }

    public ReleaseAsset? Find(UpdateProduct product, string runtime) =>
        Assets.SingleOrDefault(asset => asset.Product == product && asset.Runtime == runtime);

    private static ReleaseAsset ParseAsset(JsonElement element, ReleaseVersion version, string source)
    {
        if (element.ValueKind != JsonValueKind.Object)
        {
            throw Invalid(source, "an asset entry is not an object");
        }

        UpdateProduct product = ReadString(element, "product") switch
        {
            "cli" => UpdateProduct.Cli,
            "gui" => UpdateProduct.Gui,
            _ => throw Invalid(source, "an asset names an unknown product"),
        };
        string runtime = ReadString(element, "runtime") ?? string.Empty;
        if (!ReleaseNames.IsPublished(product, runtime))
        {
            throw Invalid(source, $"an asset names an unknown {ReleaseNames.ProductId(product)} runtime");
        }

        string archive = ReleaseNames.ArchiveName(product, version, runtime);
        string executable = ReleaseNames.ExecutableName(product, runtime);
        string? archiveSha256 = ReadString(element, "archiveSha256");
        string? executableSha256 = ReadString(element, "executableSha256");
        if (ReadString(element, "archive") != archive ||
            ReadString(element, "executable") != executable ||
            !Sha256.IsDigest(archiveSha256) ||
            !Sha256.IsDigest(executableSha256))
        {
            throw Invalid(source, $"its {ReleaseNames.ProductId(product)} {runtime} entry is not {archive} with valid digests");
        }

        return new ReleaseAsset(product, runtime, archive, archiveSha256!, executable, executableSha256!);
    }

    private static string? ReadString(JsonElement element, string name) =>
        element.TryGetProperty(name, out JsonElement value) && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;

    private static UpdateException Invalid(string source, string reason) =>
        new(UpdateErrorKind.InvalidRelease, $"The {source} is unusable: {reason}.");
}
