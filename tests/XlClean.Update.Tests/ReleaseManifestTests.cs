namespace XlClean.Update.Tests;

using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;

[TestClass]
public sealed class ReleaseManifestTests
{
    private const string Digest = "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef";

    [TestMethod]
    public void ParsesEveryPublishedAsset()
    {
        ReleaseManifest manifest = ReleaseManifest.Parse(FakeRelease.Create("4.3.0").Manifest, "manifest");

        Assert.AreEqual(new ReleaseVersion(4, 3, 0), manifest.Version);
        Assert.AreEqual("v4.3.0", manifest.Tag);
        Assert.AreEqual("xlclean-gui-4.3.0-win-x64.zip", manifest.Find(UpdateProduct.Gui, "win-x64")!.Archive);
        Assert.AreEqual("xlclean", manifest.Find(UpdateProduct.Cli, "linux-x64")!.Executable);
        Assert.IsNull(manifest.Find(UpdateProduct.Gui, "linux-x64"));
    }

    [TestMethod]
    [DataRow("""{"schemaVersion":2,"version":"4.3.0","tag":"v4.3.0","assets":[]}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.1","assets":[]}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0-rc.1","tag":"v4.3.0-rc.1","assets":[]}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.0"}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.0","assets":[{"product":"cli","runtime":"win-x64","archive":"xlclean-cli-4.3.0-win-x64.tar.gz","archiveSha256":"DIGEST","executable":"xlclean.exe","executableSha256":"DIGEST"}]}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.0","assets":[{"product":"cli","runtime":"win-x64","archive":"xlclean-cli-4.3.0-win-x64.zip","archiveSha256":"DIGEST","executable":"xlclean","executableSha256":"DIGEST"}]}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.0","assets":[{"product":"gui","runtime":"linux-x64","archive":"xlclean-gui-4.3.0-linux-x64.tar.gz","archiveSha256":"DIGEST","executable":"XlClean.exe","executableSha256":"DIGEST"}]}""")]
    [DataRow("""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.0","assets":[{"product":"cli","runtime":"win-x64","archive":"xlclean-cli-4.3.0-win-x64.zip","archiveSha256":"ABC","executable":"xlclean.exe","executableSha256":"DIGEST"}]}""")]
    [DataRow("not json")]
    public void RejectsInconsistentManifests(string json)
    {
        byte[] body = Encoding.UTF8.GetBytes(json.Replace("DIGEST", Digest, StringComparison.Ordinal));

        UpdateException exception = Assert.ThrowsExactly<UpdateException>(() => ReleaseManifest.Parse(body, "manifest"));

        Assert.AreEqual(UpdateErrorKind.InvalidRelease, exception.Kind);
    }

    [TestMethod]
    public void RejectsDuplicateAssets()
    {
        string asset = $$"""{"product":"cli","runtime":"win-x64","archive":"xlclean-cli-4.3.0-win-x64.zip","archiveSha256":"{{Digest}}","executable":"xlclean.exe","executableSha256":"{{Digest}}"}""";
        byte[] body = Encoding.UTF8.GetBytes(
            $$"""{"schemaVersion":1,"version":"4.3.0","tag":"v4.3.0","assets":[{{asset}},{{asset}}]}""");

        Assert.ThrowsExactly<UpdateException>(() => ReleaseManifest.Parse(body, "manifest"));
    }

    [TestMethod]
    [DataRow("4.2.0", true)]
    [DataRow("10.0.1", true)]
    [DataRow("4.2", false)]
    [DataRow("4.02.0", false)]
    [DataRow("4.2.0-rc.1", false)]
    [DataRow("4.2.0+abc", false)]
    [DataRow("", false)]
    public void ParsesOnlyStableVersions(string text, bool valid)
    {
        Assert.AreEqual(valid, ReleaseVersion.TryParse(text, out _));
    }

    [TestMethod]
    public void ComparesVersionsNumerically()
    {
        Assert.IsTrue(new ReleaseVersion(4, 10, 0) > new ReleaseVersion(4, 9, 9));
        Assert.IsTrue(new ReleaseVersion(5, 0, 0) > new ReleaseVersion(4, 99, 99));
        Assert.IsFalse(new ReleaseVersion(4, 2, 0) > new ReleaseVersion(4, 2, 0));
    }

    [TestMethod]
    public void FindsExactlyOneChecksumLine()
    {
        string list = $"{Digest}  xlclean-cli-4.3.0-win-x64.zip\r\n{new string('f', 64)}  xlclean-gui-4.3.0-win-x64.zip\r\n";

        Assert.AreEqual(Digest, Sha256.FindInList(list, "xlclean-cli-4.3.0-win-x64.zip"));
        Assert.IsNull(Sha256.FindInList(list, "cli-4.3.0-win-x64.zip"));
        Assert.IsNull(Sha256.FindInList(list + list, "xlclean-cli-4.3.0-win-x64.zip"));
    }
}
