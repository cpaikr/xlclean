namespace XlClean.Core;

using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.IO.Packaging;
using System.Security;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using XlClean.Core.Profiles;

/// <summary>The container format of a supported workbook.</summary>
internal enum WorkbookFormat
{
    /// <summary>An OpenXML spreadsheet package: .xlsx or .xlsm.</summary>
    OpenXml,

    /// <summary>An Excel binary workbook package: .xlsb.</summary>
    Binary,
}

/// <summary>
/// The staged copy an operation transforms, and the context it reports progress against.
/// </summary>
/// <param name="Path">The temporary copy. Operations change only this file.</param>
/// <param name="SourcePath">
/// The workbook as the operation received it, for read-only comparison: the resolved input, or for
/// a later operation of a chain a copy of what the operation before it verified.
/// </param>
/// <param name="RequestedInputPath">The input path exactly as requested, for messages and progress.</param>
/// <param name="Format">The container format, derived from the input extension.</param>
/// <param name="FileIndex">Zero-based position of the file in the batch.</param>
/// <param name="TotalFiles">Number of files in the batch.</param>
/// <param name="Progress">Optional progress sink.</param>
internal sealed record WorkbookFile(
    string Path,
    string SourcePath,
    string RequestedInputPath,
    WorkbookFormat Format,
    int FileIndex,
    int TotalFiles,
    IProgress<WorkbookProgress>? Progress)
{
    public void ReportWorksheet(string worksheetName) =>
        Progress?.Report(new WorkbookProgress(
            FileIndex,
            TotalFiles,
            RequestedInputPath,
            worksheetName,
            WorkbookStage.ProcessingWorksheet));
}

/// <summary>
/// One workbook transformation, run alone or in a chain through <see cref="WorkbookBatchPipeline"/>.
/// </summary>
/// <typeparam name="TChanges">What the operation reports for a published workbook.</typeparam>
/// <remarks>
/// An operation reports a file-level failure of its own by throwing a
/// <see cref="WorkbookFailureException"/>. Every other exception is classified by the pipeline;
/// for a binary workbook an <see cref="ArgumentException"/> from System.IO.Packaging describes
/// the package, so the pipeline reports it as an invalid workbook rather than invalid input.
/// </remarks>
internal interface IWorkbookOperation<TChanges>
    where TChanges : class
{
    /// <summary>Transforms the staged copy in place.</summary>
    TChanges Transform(WorkbookFile file, CancellationToken cancellationToken);

    /// <summary>
    /// Checks the transformed copy beyond the pipeline's reopen check. Throwing fails the file
    /// and nothing is published.
    /// </summary>
    void Verify(WorkbookFile file, TChanges changes, CancellationToken cancellationToken);
}

/// <summary>The outcome for one requested workbook.</summary>
/// <param name="OutputPath">The published workbook; null when the file failed or the batch writes none.</param>
/// <param name="Changes">What the batch reports for the workbook; null exactly when the file failed.</param>
internal sealed record WorkbookFileOutcome<TChanges>(
    string InputPath,
    string? OutputPath,
    WorkbookFailureKind FailureKind,
    string? ErrorMessage,
    TChanges? Changes)
    where TChanges : class
{
    /// <summary>Gets the warnings that hold for a published workbook whatever produced it.</summary>
    public IReadOnlyList<string> OutputWarnings { get; init; } = [];
}

/// <summary>
/// The staged copy of one input, on which operations run one after another before the pipeline
/// publishes the result once.
/// </summary>
/// <param name="file">The staged copy, with the resolved input as its source.</param>
/// <param name="snapshotPath">Names a new staging file beside the copy.</param>
internal sealed class StagedWorkbook(WorkbookFile file, Func<string> snapshotPath, CancellationToken cancellationToken)
{
    /// <summary>Gets the staged copy. Only an operation changes it.</summary>
    public string Path => file.Path;

    /// <summary>Gets the container format.</summary>
    public WorkbookFormat Format => file.Format;

    /// <summary>Gets the sheets of the staged copy after the last operation; null before the first.</summary>
    public IReadOnlyList<string>? SheetNames { get; private set; }

    /// <summary>
    /// Transforms the staged copy and verifies it against what it was before this operation. A
    /// failure throws, so a chain stops at the operation that failed and nothing is published.
    /// </summary>
    public TChanges Apply<TChanges>(IWorkbookOperation<TChanges> operation)
        where TChanges : class
    {
        ArgumentNullException.ThrowIfNull(operation);
        cancellationToken.ThrowIfCancellationRequested();

        string? snapshot = null;
        try
        {
            WorkbookFile step = file;
            if (SheetNames is not null)
            {
                // The input shows what the first operation received. A later one receives the
                // result of the one before it, which the transform overwrites.
                snapshot = snapshotPath();
                WorkbookBatchPipeline.CopyWithCancellation(file.Path, snapshot, cancellationToken);
                step = file with { SourcePath = snapshot };
            }

            TChanges changes = RunPackageStep(() => operation.Transform(step, cancellationToken));
            cancellationToken.ThrowIfCancellationRequested();
            SheetNames = file.Format == WorkbookFormat.Binary
                ? XlsbPackage.VerifyCanReopen(file.Path, cancellationToken)
                : OpenXmlWorkbook.VerifyCanReopen(file.Path);
            RunPackageStep(() =>
            {
                operation.Verify(step, changes, cancellationToken);
                return changes;
            });
            cancellationToken.ThrowIfCancellationRequested();
            return changes;
        }
        finally
        {
            WorkbookBatchPipeline.TryDeleteStagingFile(snapshot);
        }
    }

    private T RunPackageStep<T>(Func<T> step)
    {
        try
        {
            return step();
        }
        catch (ArgumentException exception) when (file.Format == WorkbookFormat.Binary)
        {
            throw XlsbPackage.MalformedPackage(exception);
        }
    }
}

/// <summary>Cancellation that keeps the outcomes of files published before it.</summary>
[SuppressMessage(
    "Design",
    "CA1032:Implement standard exception constructors",
    Justification = "Only the pipeline creates this result-carrying cancellation exception.")]
internal sealed class WorkbookBatchCanceledException<TChanges>(
    IReadOnlyList<WorkbookFileOutcome<TChanges>> completed,
    Exception innerException,
    CancellationToken cancellationToken)
    : OperationCanceledException("The workbook batch was canceled.", innerException, cancellationToken)
    where TChanges : class
{
    public IReadOnlyList<WorkbookFileOutcome<TChanges>> Completed { get; } = completed;
}

/// <summary>
/// Runs one operation, or a chain of them, over a batch of workbooks with the safety contract
/// every operation shares.
/// </summary>
/// <remarks>
/// An input workbook is never modified and an existing file is never overwritten. Each file is
/// copied to a uniquely named sibling of its output, transformed and verified there, and published
/// with a same-volume move only after the package reopens and each operation's own check passes.
/// The operations of a chain share that one copy, and each is checked against the workbook the one
/// before it left. Any failure removes the staged files, so a failed file leaves no partial or
/// intermediate output, and the batch continues with the next file.
/// </remarks>
internal static class WorkbookBatchPipeline
{
    private const int CopyBufferSize = 1024 * 1024;

    /// <summary>Gets the comparer that matches how the host file system compares paths.</summary>
    public static StringComparer PathComparer { get; } =
        OperatingSystem.IsWindows() || OperatingSystem.IsMacOS()
            ? StringComparer.OrdinalIgnoreCase
            : StringComparer.Ordinal;

    /// <summary>Runs one operation on every input; see the overload that takes a chain.</summary>
    public static IReadOnlyList<WorkbookFileOutcome<TChanges>> Run<TChanges>(
        IReadOnlyList<string> inputPaths,
        string outputDirectory,
        string outputNameSuffix,
        IWorkbookOperation<TChanges> operation,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken)
        where TChanges : class
    {
        ArgumentNullException.ThrowIfNull(operation);
        return Run(inputPaths, outputDirectory, outputNameSuffix, workbook => workbook.Apply(operation), progress, cancellationToken);
    }

    /// <summary>Processes every input in order on the calling thread.</summary>
    /// <param name="inputPaths">Workbook paths, as requested.</param>
    /// <param name="outputDirectory">Directory in which outputs are created.</param>
    /// <param name="outputNameSuffix">Text appended to each input's file name, such as <c>_수식제거</c>.</param>
    /// <param name="process">
    /// Applies at least one operation to the staged copy and reports what they changed. It may
    /// read the copy to decide which.
    /// </param>
    /// <param name="progress">Optional progress sink.</param>
    /// <param name="cancellationToken">Stops before publication and removes the staged files.</param>
    /// <returns>One outcome per requested input, in request order.</returns>
    /// <exception cref="IOException">The output directory cannot be created.</exception>
    /// <exception cref="UnauthorizedAccessException">The output directory cannot be accessed.</exception>
    /// <exception cref="WorkbookBatchCanceledException{TChanges}">
    /// Cancellation was observed after the batch started.
    /// </exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested before the batch started.</exception>
    public static IReadOnlyList<WorkbookFileOutcome<TChanges>> Run<TChanges>(
        IReadOnlyList<string> inputPaths,
        string outputDirectory,
        string outputNameSuffix,
        Func<StagedWorkbook, TChanges> process,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken)
        where TChanges : class
    {
        ArgumentNullException.ThrowIfNull(inputPaths);
        ArgumentNullException.ThrowIfNull(process);
        cancellationToken.ThrowIfCancellationRequested();

        Directory.CreateDirectory(outputDirectory);
        OutputPathAllocator outputPaths = new(
            outputDirectory,
            outputNameSuffix,
            GetNormalizedInputPaths(inputPaths));
        return RunBatch(
            inputPaths,
            (input, index) => Publish(input, index, inputPaths.Count, process, outputPaths, progress, cancellationToken),
            progress,
            cancellationToken);
    }

    /// <summary>
    /// Reads every input in order on the calling thread and writes nothing, with the same checks
    /// on each path and the same isolation of a failed file as a run that publishes.
    /// </summary>
    /// <returns>One outcome per requested input, in request order, without an output path.</returns>
    /// <exception cref="WorkbookBatchCanceledException{TChanges}">
    /// Cancellation was observed after the batch started.
    /// </exception>
    /// <exception cref="OperationCanceledException">Cancellation was requested before the batch started.</exception>
    public static IReadOnlyList<WorkbookFileOutcome<TReport>> Inspect<TReport>(
        IReadOnlyList<string> inputPaths,
        Func<string, WorkbookFormat, TReport> read,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken)
        where TReport : class
    {
        ArgumentNullException.ThrowIfNull(inputPaths);
        ArgumentNullException.ThrowIfNull(read);
        cancellationToken.ThrowIfCancellationRequested();

        return RunBatch(
            inputPaths,
            (input, _) => new WorkbookFileOutcome<TReport>(
                input.RequestedPath,
                null,
                WorkbookFailureKind.None,
                null,
                read(input.Path, input.Format)),
            progress,
            cancellationToken);
    }

    /// <summary>Deletes a staging file the pipeline or an operation created, ignoring locks.</summary>
    public static void TryDeleteStagingFile(string? path)
    {
        if (string.IsNullOrEmpty(path))
        {
            return;
        }

        try
        {
            File.Delete(path);
        }
        catch (IOException)
        {
            // The uniquely named staging file is never a user file. A later
            // process or antivirus lock may delay its removal.
        }
        catch (UnauthorizedAccessException)
        {
            // See the IOException rationale above.
        }
    }

    private static ReadOnlyCollection<WorkbookFileOutcome<T>> RunBatch<T>(
        IReadOnlyList<string> inputPaths,
        Func<WorkbookInput, int, WorkbookFileOutcome<T>> attempt,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken)
        where T : class
    {
        HashSet<string> seenInputs = new(PathComparer);
        List<WorkbookFileOutcome<T>> outcomes = new(inputPaths.Count);

        try
        {
            for (int index = 0; index < inputPaths.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();

                string inputPath = inputPaths[index];
                progress?.Report(new WorkbookProgress(
                    index,
                    inputPaths.Count,
                    inputPath,
                    null,
                    WorkbookStage.StartingFile));

                int position = index;
                outcomes.Add(IsolateFailure(inputPath, seenInputs, input => attempt(input, position)));

                progress?.Report(new WorkbookProgress(
                    index + 1,
                    inputPaths.Count,
                    inputPath,
                    null,
                    WorkbookStage.CompletedFile));
            }
        }
        catch (OperationCanceledException exception) when (cancellationToken.IsCancellationRequested)
        {
            throw new WorkbookBatchCanceledException<T>(
                outcomes.AsReadOnly(),
                exception,
                cancellationToken);
        }

        return outcomes.AsReadOnly();
    }

    [SuppressMessage(
        "Design",
        "CA1031:Do not catch general exception types",
        Justification = "A batch must isolate unexpected failures to the affected workbook and continue safely.")]
    private static WorkbookFileOutcome<T> IsolateFailure<T>(
        string requestedInputPath,
        HashSet<string> seenInputs,
        Func<WorkbookInput, WorkbookFileOutcome<T>> attempt)
        where T : class
    {
        try
        {
            string inputPath = Path.GetFullPath(requestedInputPath);
            WorkbookFormat format = GetFormat(inputPath);
            if (!File.Exists(inputPath))
            {
                throw new FileNotFoundException("The input workbook does not exist.", inputPath);
            }

            if (!seenInputs.Add(inputPath))
            {
                return Failure<T>(
                    requestedInputPath,
                    WorkbookFailureKind.InvalidInput,
                    "The same input workbook was requested more than once.");
            }

            return attempt(new WorkbookInput(inputPath, requestedInputPath, format));
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (WorkbookFailureException exception)
        {
            return Failure<T>(requestedInputPath, exception.Kind, exception.Message);
        }
        catch (Exception exception) when (
            exception is ArgumentException or FileNotFoundException or NotSupportedException or
                PathTooLongException or SecurityException)
        {
            return Failure<T>(requestedInputPath, WorkbookFailureKind.InvalidInput, exception.Message);
        }
        catch (Exception exception) when (
            exception is FileFormatException or InvalidDataException or OpenXmlPackageException or
                XmlException or FormatException or InvalidOperationException or OverflowException)
        {
            return Failure<T>(requestedInputPath, WorkbookFailureKind.InvalidWorkbook, exception.Message);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            return Failure<T>(requestedInputPath, WorkbookFailureKind.FileAccess, exception.Message);
        }
        catch (Exception exception)
        {
            return Failure<T>(requestedInputPath, WorkbookFailureKind.Unexpected, exception.Message);
        }
    }

    private static WorkbookFileOutcome<TChanges> Publish<TChanges>(
        WorkbookInput input,
        int index,
        int totalFiles,
        Func<StagedWorkbook, TChanges> process,
        OutputPathAllocator outputPaths,
        IProgress<WorkbookProgress>? progress,
        CancellationToken cancellationToken)
        where TChanges : class
    {
        string outputPath = outputPaths.Allocate(input.Path);
        string? temporaryPath = CreateTemporaryPath(outputPath);
        try
        {
            CopyWithCancellation(input.Path, temporaryPath, cancellationToken);
            StagedWorkbook workbook = new(
                new WorkbookFile(
                    temporaryPath,
                    input.Path,
                    input.RequestedPath,
                    input.Format,
                    index,
                    totalFiles,
                    progress),
                () => CreateTemporaryPath(outputPath),
                cancellationToken);
            TChanges changes = process(workbook);
            IReadOnlyList<string> sheetNames = workbook.SheetNames ??
                throw new UnreachableException("No operation ran, so the staged copy was never verified.");

            string publishedPath = PublishWithUniqueName(
                temporaryPath,
                outputPath,
                input.Path,
                outputPaths,
                cancellationToken);
            temporaryPath = null;

            return new WorkbookFileOutcome<TChanges>(
                input.RequestedPath,
                publishedPath,
                WorkbookFailureKind.None,
                null,
                changes)
            {
                OutputWarnings = RuleSheet.IsIn(sheetNames) ? [RuleSheet.KeptWarning] : [],
            };
        }
        finally
        {
            TryDeleteStagingFile(temporaryPath);
        }
    }

    private static WorkbookFormat GetFormat(string inputPath)
    {
        string extension = Path.GetExtension(inputPath);
        if (extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ||
            extension.Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
        {
            return WorkbookFormat.OpenXml;
        }

        if (extension.Equals(".xlsb", StringComparison.OrdinalIgnoreCase))
        {
            return WorkbookFormat.Binary;
        }

        throw new ArgumentException(
            $"Unsupported workbook extension '{extension}'. Use .xlsx, .xlsm, or .xlsb.",
            nameof(inputPath));
    }

    private static HashSet<string> GetNormalizedInputPaths(IReadOnlyList<string> requestedPaths)
    {
        HashSet<string> paths = new(PathComparer);
        foreach (string requestedPath in requestedPaths)
        {
            try
            {
                paths.Add(Path.GetFullPath(requestedPath));
            }
            catch (Exception exception) when (
                exception is ArgumentException or NotSupportedException or PathTooLongException or SecurityException)
            {
                // The per-file attempt returns a precise invalid-input result.
            }
        }

        return paths;
    }

    /// <summary>Copies a file to a new one that must not exist yet.</summary>
    public static void CopyWithCancellation(
        string inputPath,
        string outputPath,
        CancellationToken cancellationToken)
    {
        using FileStream input = new(
            inputPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.Read,
            CopyBufferSize,
            FileOptions.SequentialScan);
        using FileStream output = new(
            outputPath,
            FileMode.CreateNew,
            FileAccess.Write,
            FileShare.None,
            CopyBufferSize,
            FileOptions.SequentialScan);

        byte[] buffer = new byte[CopyBufferSize];
        int bytesRead;
        while ((bytesRead = input.Read(buffer, 0, buffer.Length)) > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            output.Write(buffer, 0, bytesRead);
        }

        output.Flush(flushToDisk: true);
    }

    private static string CreateTemporaryPath(string outputPath)
    {
        string directory = Path.GetDirectoryName(outputPath)!;
        string fileName = Path.GetFileNameWithoutExtension(outputPath);
        string extension = Path.GetExtension(outputPath);
        return Path.Combine(
            directory,
            $".xlclean-{fileName}-{Guid.NewGuid():N}.tmp{extension}");
    }

    private static string PublishWithUniqueName(
        string temporaryPath,
        string initialOutputPath,
        string inputPath,
        OutputPathAllocator outputPaths,
        CancellationToken cancellationToken)
    {
        string outputPath = initialOutputPath;

        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();

            try
            {
                File.Move(temporaryPath, outputPath, overwrite: false);
                return outputPath;
            }
            catch (IOException) when (Path.Exists(outputPath))
            {
                outputPath = outputPaths.Allocate(inputPath);
            }
        }
    }

    private static WorkbookFileOutcome<TChanges> Failure<TChanges>(
        string inputPath,
        WorkbookFailureKind failureKind,
        string message)
        where TChanges : class =>
        new(inputPath, null, failureKind, message, null);

    /// <summary>An input that exists, has a supported extension, and appears first in the batch.</summary>
    /// <param name="Path">The resolved path.</param>
    /// <param name="RequestedPath">The path exactly as requested, for messages and progress.</param>
    private sealed record WorkbookInput(string Path, string RequestedPath, WorkbookFormat Format);

    /// <summary>
    /// Hands out output names that collide with no existing file, no input of the batch, and no
    /// name already handed out: <c>Book_suffix.xlsx</c>, then <c>Book_suffix (2).xlsx</c>, and so on.
    /// </summary>
    private sealed class OutputPathAllocator(
        string outputDirectory,
        string suffix,
        IEnumerable<string> inputPaths)
    {
        private readonly HashSet<string> reservedPaths = new(inputPaths, PathComparer);

        public string Allocate(string inputPath)
        {
            string baseName = $"{Path.GetFileNameWithoutExtension(inputPath)}{suffix}";
            string extension = Path.GetExtension(inputPath);

            for (int sequence = 1; sequence < int.MaxValue; sequence++)
            {
                string sequenceSuffix = sequence == 1 ? string.Empty : $" ({sequence})";
                string candidate = Path.Combine(outputDirectory, $"{baseName}{sequenceSuffix}{extension}");

                if (!Path.Exists(candidate) && reservedPaths.Add(candidate))
                {
                    return candidate;
                }
            }

            throw new IOException($"No available output name could be allocated for '{inputPath}'.");
        }
    }
}
