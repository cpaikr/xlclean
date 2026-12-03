namespace XlClean.App;

using System.ComponentModel;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using XlClean.Update;

/// <summary>The startup update check and the upgrade it offers.</summary>
internal sealed partial class MainForm
{
    private readonly LinkLabel updateLink = new();
    private readonly CancellationTokenSource updateCheckCancellation = new();
    private CancellationTokenSource? updateCancellation;
    private UpdateCheckResult? availableUpdate;

    private bool IsUpdating => updateCancellation is not null;

    private void ConfigureUpdateLink()
    {
        updateLink.AutoSize = true;
        updateLink.Margin = new Padding(0, 9, 16, 0);
        updateLink.TabIndex = 2;
        updateLink.Visible = false;
        updateLink.LinkClicked += UpdateLink_LinkClicked;
    }

    // The check runs once per start in the background and stays silent unless
    // a newer release can replace this installation.
    [SuppressMessage(
        "Design",
        "CA1031:Do not catch general exception types",
        Justification = "A failed background check must never interrupt the user's work.")]
    private async Task CheckForUpdateAsync()
    {
        if (DesktopUpdates.IsCheckDisabled)
        {
            return;
        }

        try
        {
            using SelfUpdater updater = DesktopUpdates.CreateUpdater();
            UpdateCheckResult result = await updater.CheckAsync(updateCheckCancellation.Token);
            if (result.UpdateAvailable && !IsDisposed)
            {
                ShowUpdateOffer(result);
            }
        }
        catch (Exception)
        {
            // Offline, a development build, or a copy that is not a release:
            // there is nothing to offer.
        }
    }

    private void ShowUpdateOffer(UpdateCheckResult offer)
    {
        availableUpdate = offer;
        updateLink.Text = DesktopUpdates.OfferText(offer);
        updateLink.AccessibleName = $"xlclean {offer.Latest} 업데이트";
        updateLink.AccessibleDescription = "새 버전을 내려받아 확인한 뒤 프로그램을 다시 시작합니다.";
        toolTip.SetToolTip(updateLink, $"현재 버전 {offer.Current}, 새 버전 {offer.Latest}");
        updateLink.Enabled = !isProcessing;
        updateLink.Visible = true;
    }

    [SuppressMessage(
        "Design",
        "CA1031:Do not catch general exception types",
        Justification = "Any upgrade failure is reported in a dialog instead of ending the app.")]
    private async void UpdateLink_LinkClicked(object? sender, LinkLabelLinkClickedEventArgs e)
    {
        if (isProcessing || availableUpdate is not { } offer)
        {
            return;
        }

        DialogResult choice = MessageBox.Show(
            this,
            DesktopUpdates.ConfirmationText(offer),
            "xlclean 업데이트",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question,
            MessageBoxDefaultButton.Button1);
        if (choice != DialogResult.Yes)
        {
            return;
        }

        isProcessing = true;
        updateCancellation = new CancellationTokenSource();
        progressBar.Maximum = 100;
        progressBar.Value = 0;
        SetProcessingState(processing: true);

        UpdateCheckResult? result = null;
        Exception? failure = null;
        bool canceled = false;
        try
        {
            using SelfUpdater updater = DesktopUpdates.CreateUpdater();
            Progress<UpdateProgress> progress = new(ShowUpdateProgress);
            result = await updater.UpgradeAsync(progress, updateCancellation.Token);
        }
        catch (OperationCanceledException)
        {
            canceled = true;
        }
        catch (Exception exception)
        {
            failure = exception;
        }
        finally
        {
            isProcessing = false;
            updateCancellation.Dispose();
            updateCancellation = null;
            SetProcessingState(processing: false);
        }

        if (closeAfterCancellation)
        {
            allowClose = true;
            BeginInvoke(new Action(Close));
            return;
        }

        if (canceled)
        {
            progressBar.Value = 0;
            SetStatus("업데이트를 취소했습니다. 현재 버전은 그대로입니다.");
            return;
        }

        if (failure is not null)
        {
            progressBar.Value = 0;
            bool recoveryRequired = failure is UpdateException { Kind: UpdateErrorKind.RecoveryRequired };
            SetStatus(recoveryRequired ? "업데이트를 마치지 못했습니다. 안내에 따라 복구하세요." : "업데이트하지 못했습니다. 현재 버전은 그대로입니다.");
            MessageBox.Show(
                this,
                DesktopUpdates.FailureText(failure, offer.ReleasePage),
                "업데이트 실패",
                MessageBoxButtons.OK,
                recoveryRequired ? MessageBoxIcon.Error : MessageBoxIcon.Warning);
            return;
        }

        if (result is { UpdateAvailable: true })
        {
            Restart(result);
        }
        else
        {
            updateLink.Visible = false;
            SetStatus("이미 최신 버전입니다.");
        }
    }

    private void ShowUpdateProgress(UpdateProgress progress)
    {
        SetStatus(DesktopUpdates.DescribeProgress(progress));
        if (DesktopUpdates.DownloadPercent(progress) is int percent)
        {
            progressBar.Value = percent;
        }
        else if (progress.Stage is UpdateStage.Verifying or UpdateStage.Installing)
        {
            progressBar.Value = progressBar.Maximum;
        }
    }

    // The new executable now sits at this one's path; this process keeps
    // running from the copy set aside, which the next start removes.
    private void Restart(UpdateCheckResult result)
    {
        SetStatus($"xlclean {result.Latest} 버전으로 다시 시작합니다...");
        try
        {
            Process.Start(new ProcessStartInfo(result.ExecutablePath) { UseShellExecute = false })?.Dispose();
        }
        catch (Exception exception) when (exception is Win32Exception or InvalidOperationException)
        {
            MessageBox.Show(
                this,
                $"xlclean {result.Latest} 버전을 설치했지만 자동으로 시작하지 못했습니다. 프로그램을 다시 열어 주세요.\n\n{exception.Message}",
                "다시 시작 필요",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }

        allowClose = true;
        Close();
    }

    private bool RequestUpdateCancellation()
    {
        if (updateCancellation is null)
        {
            return false;
        }

        updateCancellation.Cancel();
        cancelButton.Enabled = false;
        SetStatus("업데이트 취소 중...");
        return true;
    }
}
