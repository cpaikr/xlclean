namespace XlClean.App;

using System.Globalization;
using XlClean.Update;

/// <summary>The desktop app's update settings and the text it shows for updates.</summary>
internal static class DesktopUpdates
{
    /// <summary>Setting this environment variable to 1 turns off the startup check.</summary>
    public const string DisableCheckVariable = "XLCLEAN_NO_UPDATE_CHECK";

    public static string Version { get; } = ReleaseVersion.ReadBuildVersion(typeof(DesktopUpdates).Assembly);

    public static bool IsCheckDisabled => Environment.GetEnvironmentVariable(DisableCheckVariable) == "1";

    public static SelfUpdater CreateUpdater() =>
        new(UpdateTarget.ForCurrentProcess(UpdateProduct.Gui, Version));

    public static string OfferText(UpdateCheckResult offer) => $"새 버전 {offer.Latest} 업데이트(&U)";

    public static string ConfirmationText(UpdateCheckResult offer) =>
        $"xlclean {offer.Latest} 버전으로 업데이트할까요?\n\n" +
        $"현재 버전: {offer.Current}\n\n" +
        "새 버전을 내려받아 게시된 체크섬과 대조한 뒤 이 프로그램을 바꾸고 다시 시작합니다. " +
        "Excel 파일에는 영향이 없습니다.";

    public static string DescribeProgress(UpdateProgress progress)
    {
        ArgumentNullException.ThrowIfNull(progress);
        return progress.Stage switch
        {
            UpdateStage.Checking => "업데이트 확인 중...",
            UpdateStage.Downloading when progress.TotalBytes is > 0 =>
                $"새 버전 내려받는 중 · {Megabytes(progress.BytesReceived)} / {Megabytes(progress.TotalBytes.Value)}",
            UpdateStage.Downloading => $"새 버전 내려받는 중 · {Megabytes(progress.BytesReceived)}",
            UpdateStage.Verifying => "내려받은 파일 확인 중...",
            UpdateStage.Installing => "새 버전 설치 중...",
            _ => throw new ArgumentOutOfRangeException(nameof(progress), progress.Stage, null),
        };
    }

    /// <summary>Download progress as a percentage, or null when it is not known.</summary>
    public static int? DownloadPercent(UpdateProgress progress)
    {
        ArgumentNullException.ThrowIfNull(progress);
        return progress is { Stage: UpdateStage.Downloading, TotalBytes: > 0 }
            ? (int)Math.Clamp(progress.BytesReceived * 100 / progress.TotalBytes.Value, 0, 100)
            : null;
    }

    public static string FailureText(Exception failure, Uri releasePage)
    {
        ArgumentNullException.ThrowIfNull(failure);
        ArgumentNullException.ThrowIfNull(releasePage);
        UpdateException? update = failure as UpdateException;
        string summary = update?.Kind == UpdateErrorKind.RecoveryRequired
            ? "업데이트 중 문제가 생겨 이전 버전을 완전히 되돌리지 못했습니다. 아래 안내대로 복구하거나 릴리스 페이지에서 다시 내려받으세요."
            : "업데이트하지 못했습니다. 현재 버전은 그대로입니다.";
        string hint = update?.Hint is { } text ? $"\n\n{text}" : string.Empty;
        return $"{summary}\n\n{failure.Message}{hint}\n\n릴리스 페이지: {releasePage.AbsoluteUri}";
    }

    private static string Megabytes(long bytes) =>
        string.Create(CultureInfo.CurrentCulture, $"{bytes / 1048576.0:0.0}MB");
}
