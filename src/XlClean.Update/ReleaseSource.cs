namespace XlClean.Update;

using System.Net;
using System.Security.Cryptography;

/// <summary>
/// Reads public release assets over HTTPS with size and time bounds. Release
/// downloads need no login and are not subject to the GitHub API rate limit.
/// </summary>
internal sealed class ReleaseSource : IDisposable
{
    public static readonly Uri DefaultOrigin = new("https://github.com/cpaikr/xlclean/");

    private static readonly TimeSpan MetadataTimeout = TimeSpan.FromSeconds(20);
    private static readonly TimeSpan ArchiveTimeout = TimeSpan.FromMinutes(15);

    private readonly HttpClient client;
    private readonly Uri origin;

    public ReleaseSource(HttpMessageHandler? handler, Uri? origin, string userAgent)
    {
        client = handler is null ? new HttpClient() : new HttpClient(handler, disposeHandler: false);
        client.Timeout = Timeout.InfiniteTimeSpan;
        client.DefaultRequestHeaders.UserAgent.ParseAdd(userAgent);
        this.origin = origin ?? DefaultOrigin;
    }

    public Uri LatestManifest => new(origin, $"releases/latest/download/{ReleaseNames.ManifestFile}");

    public Uri Asset(string tag, string name) => new(origin, $"releases/download/{tag}/{name}");

    public Uri ReleasePage(string tag) => new(origin, $"releases/tag/{tag}");

    public void Dispose() => client.Dispose();

    /// <summary>Returns the body, or null when the asset does not exist.</summary>
    public async Task<byte[]?> GetSmallAsync(Uri uri, int maximumBytes, string label, CancellationToken cancellationToken)
    {
        using CancellationTokenSource timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(MetadataTimeout);
        try
        {
            using HttpResponseMessage? response = await SendAsync(uri, label, timeout.Token).ConfigureAwait(false);
            if (response is null)
            {
                return null;
            }

            Stream body = await response.Content.ReadAsStreamAsync(timeout.Token).ConfigureAwait(false);
            await using (body.ConfigureAwait(false))
            {
                using MemoryStream buffer = new();
                await CopyBoundedAsync(body, buffer, maximumBytes, label, null, null, timeout.Token).ConfigureAwait(false);
                return buffer.ToArray();
            }
        }
        catch (Exception exception) when (IsTimeout(exception, cancellationToken))
        {
            throw TimedOut(label, MetadataTimeout, exception);
        }
        catch (HttpIOException exception)
        {
            throw Interrupted(label, exception);
        }
    }

    /// <summary>Streams an asset into a new file and returns its SHA-256, or null when it does not exist.</summary>
    public async Task<string?> DownloadAsync(
        Uri uri,
        string destinationPath,
        long maximumBytes,
        string label,
        IProgress<UpdateProgress>? progress,
        CancellationToken cancellationToken)
    {
        using CancellationTokenSource timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(ArchiveTimeout);
        try
        {
            using HttpResponseMessage? response = await SendAsync(uri, label, timeout.Token).ConfigureAwait(false);
            if (response is null)
            {
                return null;
            }

            long? total = response.Content.Headers.ContentLength;
            if (total > maximumBytes)
            {
                throw TooLarge(label, maximumBytes);
            }

            using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            Stream body = await response.Content.ReadAsStreamAsync(timeout.Token).ConfigureAwait(false);
            await using (body.ConfigureAwait(false))
            {
                FileStream file = new(destinationPath, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                await using (file.ConfigureAwait(false))
                {
                    await CopyBoundedAsync(body, file, maximumBytes, label, hash, bytes =>
                        progress?.Report(new UpdateProgress(UpdateStage.Downloading, bytes, total)), timeout.Token)
                        .ConfigureAwait(false);
                    file.Flush(flushToDisk: true);
                }
            }

            return Convert.ToHexStringLower(hash.GetHashAndReset());
        }
        catch (Exception exception) when (IsTimeout(exception, cancellationToken))
        {
            throw TimedOut(label, ArchiveTimeout, exception);
        }
        catch (HttpIOException exception)
        {
            throw Interrupted(label, exception);
        }
        catch (IOException exception)
        {
            throw new UpdateException(
                UpdateErrorKind.UpgradeFailed,
                $"Could not save the {label} beside the installation; the installation was not changed.",
                "Check free disk space and write permission for the installation folder.",
                exception);
        }
    }

    private async Task<HttpResponseMessage?> SendAsync(Uri uri, string label, CancellationToken cancellationToken)
    {
        HttpResponseMessage response;
        try
        {
            response = await client
                .GetAsync(uri, HttpCompletionOption.ResponseHeadersRead, cancellationToken)
                .ConfigureAwait(false);
        }
        catch (HttpRequestException exception)
        {
            throw new UpdateException(
                UpdateErrorKind.Network,
                $"Could not download the {label} from {uri.Host}: {exception.Message}",
                "Check the internet connection, then retry.",
                exception);
        }

        if (response.StatusCode == HttpStatusCode.NotFound)
        {
            response.Dispose();
            return null;
        }

        if (!response.IsSuccessStatusCode)
        {
            int status = (int)response.StatusCode;
            response.Dispose();
            throw new UpdateException(
                UpdateErrorKind.Network,
                $"The release host answered HTTP {status} for the {label}.",
                "Retry later.");
        }

        return response;
    }

    private static async Task CopyBoundedAsync(
        Stream source,
        Stream destination,
        long maximumBytes,
        string label,
        IncrementalHash? hash,
        Action<long>? reportBytes,
        CancellationToken cancellationToken)
    {
        byte[] buffer = new byte[81920];
        long copied = 0;
        long lastReported = 0;
        int read;
        while ((read = await source.ReadAsync(buffer, cancellationToken).ConfigureAwait(false)) > 0)
        {
            copied += read;
            if (copied > maximumBytes)
            {
                throw TooLarge(label, maximumBytes);
            }

            hash?.AppendData(buffer, 0, read);
            await destination.WriteAsync(buffer.AsMemory(0, read), cancellationToken).ConfigureAwait(false);
            if (reportBytes is not null && copied - lastReported >= 1 << 20)
            {
                reportBytes(copied);
                lastReported = copied;
            }
        }

        reportBytes?.Invoke(copied);
    }

    // Only the internal deadline is a timeout; the caller's cancellation propagates as is.
    private static bool IsTimeout(Exception exception, CancellationToken cancellationToken) =>
        exception is OperationCanceledException && !cancellationToken.IsCancellationRequested;

    private static UpdateException TimedOut(string label, TimeSpan limit, Exception exception) =>
        new(
            UpdateErrorKind.Network,
            $"The {label} download did not finish within {limit.TotalMinutes:0.#} minutes.",
            "Check the internet connection, then retry.",
            exception);

    private static UpdateException Interrupted(string label, HttpIOException exception) =>
        new(
            UpdateErrorKind.Network,
            $"The {label} download was interrupted: {exception.Message}",
            "Check the internet connection, then retry.",
            exception);

    private static UpdateException TooLarge(string label, long maximumBytes) =>
        new(
            UpdateErrorKind.InvalidRelease,
            $"The {label} is larger than the {maximumBytes >> 20} MiB an xlclean release asset may be.");
}
