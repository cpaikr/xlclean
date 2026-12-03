namespace XlClean.App.Tests;

using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.App;
using XlClean.Update;

[TestClass]
public sealed class DesktopUpdatesTests
{
    private static readonly UpdateCheckResult Offer = new(
        new ReleaseVersion(4, 2, 0),
        new ReleaseVersion(4, 3, 0),
        new Uri("https://github.com/cpaikr/xlclean/releases/tag/v4.3.0"),
        @"C:\Apps\xlclean\XlClean.exe");

    [TestMethod]
    public void OfferNamesTheNewVersionWithItsAccessKey()
    {
        Assert.AreEqual("새 버전 4.3.0 업데이트(&U)", DesktopUpdates.OfferText(Offer));
        StringAssert.Contains(DesktopUpdates.ConfirmationText(Offer), "현재 버전: 4.2.0");
    }

    [TestMethod]
    public void DownloadProgressShowsSizeAndPercent()
    {
        UpdateProgress progress = new(UpdateStage.Downloading, 25L << 20, 50L << 20);

        StringAssert.Contains(DesktopUpdates.DescribeProgress(progress), "25.0MB / 50.0MB");
        Assert.AreEqual(50, DesktopUpdates.DownloadPercent(progress));
        Assert.IsNull(DesktopUpdates.DownloadPercent(new UpdateProgress(UpdateStage.Downloading, 1024)));
        Assert.IsNull(DesktopUpdates.DownloadPercent(new UpdateProgress(UpdateStage.Verifying)));
    }

    [TestMethod]
    [DataRow(UpdateErrorKind.Network, "현재 버전은 그대로입니다")]
    [DataRow(UpdateErrorKind.RecoveryRequired, "완전히 되돌리지 못했습니다")]
    public void FailureExplainsTheStateAndTheNextStep(UpdateErrorKind kind, string summary)
    {
        string text = DesktopUpdates.FailureText(
            new UpdateException(kind, "Technical detail.", "Do this next."),
            Offer.ReleasePage);

        StringAssert.Contains(text, summary);
        StringAssert.Contains(text, "Technical detail.");
        StringAssert.Contains(text, "Do this next.");
        StringAssert.Contains(text, Offer.ReleasePage.AbsoluteUri);
    }
}
