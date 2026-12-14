namespace XlClean.Core.Profiles;

using System.Diagnostics.CodeAnalysis;
using XlClean.Core.Extract;

/// <summary>Describes one immutable batch that runs the same profile name on every workbook.</summary>
public sealed class ProfileRunRequest
{
    /// <summary>Initializes a new profile-run request.</summary>
    /// <param name="inputPaths">Workbook paths to process in order.</param>
    /// <param name="outputDirectory">Directory in which outputs are created.</param>
    /// <param name="profileName">The profile to run, matched ignoring case in each workbook's own rules.</param>
    /// <exception cref="ArgumentException">
    /// An input path is blank, the input sequence is empty, the output directory is invalid, or no
    /// profile can have the name.
    /// </exception>
    public ProfileRunRequest(IEnumerable<string> inputPaths, string outputDirectory, string profileName)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
        ArgumentNullException.ThrowIfNull(profileName);
        if (!CleaningProfile.IsValidName(profileName))
        {
            throw new ArgumentException($"Profile name '{profileName}' {CleaningProfile.NameRule}.", nameof(profileName));
        }

        InputPaths = ProfileListRequest.CheckInputs(inputPaths);
        OutputDirectory = Path.GetFullPath(outputDirectory);
        ProfileName = profileName;
    }

    /// <summary>Gets the workbook paths to process in order.</summary>
    public IReadOnlyList<string> InputPaths { get; }

    /// <summary>Gets the destination directory.</summary>
    public string OutputDirectory { get; }

    /// <summary>Gets the profile to run, as requested; each output is named after it.</summary>
    public string ProfileName { get; }

    /// <summary>Skips the final metadata cleanup for every file in this batch.</summary>
    public bool KeepMetadata { get; init; }
}

/// <summary>Describes one immutable batch of workbooks whose profiles are listed.</summary>
public sealed class ProfileListRequest
{
    /// <summary>Initializes a new profile-list request.</summary>
    /// <param name="inputPaths">Workbook paths to read in order.</param>
    /// <exception cref="ArgumentException">An input path is blank, or the input sequence is empty.</exception>
    public ProfileListRequest(IEnumerable<string> inputPaths) => InputPaths = CheckInputs(inputPaths);

    /// <summary>Gets the workbook paths to read in order.</summary>
    public IReadOnlyList<string> InputPaths { get; }

    internal static IReadOnlyList<string> CheckInputs(IEnumerable<string> inputPaths)
    {
        ArgumentNullException.ThrowIfNull(inputPaths);
        string[] inputs = inputPaths.ToArray();
        if (inputs.Length == 0)
        {
            throw new ArgumentException("At least one input workbook is required.", nameof(inputPaths));
        }

        return inputs.Any(string.IsNullOrWhiteSpace)
            ? throw new ArgumentException("Input workbook paths cannot be blank.", nameof(inputPaths))
            : Array.AsReadOnly(inputs);
    }
}

/// <summary>What each step of a profile changed in one published workbook.</summary>
/// <param name="Profile">The profile that ran, as requested.</param>
/// <param name="Extract">What extraction, which every profile runs, changed.</param>
/// <param name="Values">What formula removal changed; null when the profile does not run it.</param>
/// <param name="Styles">What style cleanup changed; null when the profile does not run it.</param>
public sealed record ProfileRunChanges(
    string Profile,
    SheetExtractionChanges Extract,
    ProfileValuesChanges? Values,
    StyleCleanupChanges? Styles)
{
    /// <summary>Categories removed by metadata cleanup, without their private values.</summary>
    public IReadOnlyList<string> RemovedMetadata { get; init; } = [];
}

/// <summary>
/// What the formula-removal step of a profile changed. Each count means what it means in a
/// <see cref="FormulaRemovalFileResult"/>, for the sheets extraction kept.
/// </summary>
public sealed record ProfileValuesChanges(
    int RemovedFormulaCount,
    int RemovedTableFormulaDefinitionCount,
    int ProcessedSheetCount,
    int ExcludedSheetCount);

/// <summary>The observable outcome for one input workbook.</summary>
/// <typeparam name="TReport">What a successful file reports.</typeparam>
/// <param name="OutputPath">The published workbook; null when the file failed or profiles were only listed.</param>
/// <param name="Report">The report; null exactly when the workbook failed.</param>
public sealed record ProfileFileResult<TReport>(
    string InputPath,
    string? OutputPath,
    WorkbookFailureKind FailureKind,
    string? ErrorMessage,
    TReport? Report,
    IReadOnlyList<string> Warnings)
    where TReport : class;

/// <summary>Reports cancellation while retaining results for files that finished before it.</summary>
/// <typeparam name="TReport">What a successful file reports.</typeparam>
[SuppressMessage(
    "Design",
    "CA1032:Implement standard exception constructors",
    Justification = "Only the engine creates this result-carrying cancellation exception.")]
public sealed class ProfileBatchCanceledException<TReport> : OperationCanceledException
    where TReport : class
{
    /// <summary>Initializes a cancellation result for a partially completed batch.</summary>
    /// <param name="completed">Files completed before cancellation was observed.</param>
    /// <param name="cancellationToken">The token that canceled the operation.</param>
    /// <param name="innerException">The cancellation exception raised inside the engine.</param>
    public ProfileBatchCanceledException(
        IReadOnlyList<ProfileFileResult<TReport>> completed,
        CancellationToken cancellationToken,
        Exception? innerException = null)
        : base("The profile batch was canceled.", innerException, cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(completed);
        Completed = completed;
    }

    /// <summary>Gets the results of the files completed before cancellation.</summary>
    public IReadOnlyList<ProfileFileResult<TReport>> Completed { get; }
}

/// <summary>
/// Cleans each workbook by a named profile from its own <see cref="RuleSheet"/>: sheet extraction,
/// then formula removal and style cleanup when the profile turns them on.
/// </summary>
/// <remarks>
/// The rules are in plans/profiles.md. The steps run in order on one staged copy, each checked by
/// its own verifier, and <see cref="WorkbookBatchPipeline"/> publishes the result once. Extraction
/// always runs because it is what removes the rule sheet and the VBA project.
/// </remarks>
public static class ProfileEngine
{
    /// <summary>Runs the requested profile on every workbook sequentially on a worker thread.</summary>
    /// <param name="request">Immutable inputs.</param>
    /// <param name="progress">Optional coarse progress sink; a worksheet is reported once for each step that rewrites it.</param>
    /// <param name="cancellationToken">Stops before publication and removes temporary files.</param>
    /// <returns>One explicit result for every requested input path.</returns>
    /// <exception cref="IOException">The output directory cannot be created or resolved.</exception>
    /// <exception cref="UnauthorizedAccessException">The output directory cannot be accessed.</exception>
    /// <exception cref="ProfileBatchCanceledException{TReport}">
    /// Cancellation was observed after the batch started. The exception retains completed results.
    /// </exception>
    /// <exception cref="OperationCanceledException">Cancellation prevented the worker from starting.</exception>
    public static Task<IReadOnlyList<ProfileFileResult<ProfileRunChanges>>> RunAsync(
        ProfileRunRequest request,
        IProgress<WorkbookProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        return RunBatch(
            () => WorkbookBatchPipeline.Run(
                request.InputPaths,
                request.OutputDirectory,
                $"_{request.ProfileName}",
                workbook => Clean(workbook, request, cancellationToken),
                progress,
                cancellationToken),
            report => (report.Changes, report.Warnings),
            cancellationToken);
    }

    /// <summary>Reads and checks the rules of every workbook sequentially on a worker thread, and writes nothing.</summary>
    /// <param name="request">Immutable inputs.</param>
    /// <param name="progress">Optional coarse progress sink.</param>
    /// <param name="cancellationToken">Stops before the next workbook.</param>
    /// <returns>
    /// For every requested input path, its profiles in the order of their first rows. A workbook
    /// fails when its rules are not valid or a profile names sheets that cannot be kept.
    /// </returns>
    /// <exception cref="ProfileBatchCanceledException{TReport}">
    /// Cancellation was observed after the batch started. The exception retains completed results.
    /// </exception>
    /// <exception cref="OperationCanceledException">Cancellation prevented the worker from starting.</exception>
    public static Task<IReadOnlyList<ProfileFileResult<IReadOnlyList<CleaningProfile>>>> ListAsync(
        ProfileListRequest request,
        IProgress<WorkbookProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        return RunBatch(
            () => WorkbookBatchPipeline.Inspect(
                request.InputPaths,
                (path, format) => List(path, format, cancellationToken),
                progress,
                cancellationToken),
            profiles => (profiles, Array.Empty<string>()),
            cancellationToken);
    }

    private static Task<IReadOnlyList<ProfileFileResult<TReport>>> RunBatch<TChanges, TReport>(
        Func<IReadOnlyList<WorkbookFileOutcome<TChanges>>> run,
        Func<TChanges, (TReport Report, IReadOnlyList<string> Warnings)> describe,
        CancellationToken cancellationToken)
        where TChanges : class
        where TReport : class
    {
        return Task.Run(
            () =>
            {
                try
                {
                    return ToResults(run());
                }
                catch (WorkbookBatchCanceledException<TChanges> exception)
                {
                    throw new ProfileBatchCanceledException<TReport>(
                        ToResults(exception.Completed),
                        exception.CancellationToken,
                        exception.InnerException);
                }
            },
            cancellationToken);

        IReadOnlyList<ProfileFileResult<TReport>> ToResults(IReadOnlyList<WorkbookFileOutcome<TChanges>> outcomes) =>
            Array.AsReadOnly([.. outcomes.Select(outcome =>
            {
                (TReport? report, IReadOnlyList<string> warnings) = outcome.Changes is { } changes ? describe(changes) : (null, []);
                return new ProfileFileResult<TReport>(
                    outcome.InputPath,
                    outcome.OutputPath,
                    outcome.FailureKind,
                    outcome.ErrorMessage,
                    report,
                    [.. warnings, .. outcome.OutputWarnings]);
            })]);
    }

    private static ProfileRunReport Clean(StagedWorkbook workbook, ProfileRunRequest request, CancellationToken cancellationToken)
    {
        string profileName = request.ProfileName;
        WorkbookRules rules = RuleSheetReader.Read(workbook.Path, workbook.Format, cancellationToken);
        CleaningProfile profile = rules.Profiles.FirstOrDefault(candidate => string.Equals(candidate.Name, profileName, StringComparison.OrdinalIgnoreCase)) ??
            throw new RuleSheetException(rules.Profiles.Count == 0
                ? $"The '{RuleSheet.Name}' sheet has no profiles."
                : $"The '{RuleSheet.Name}' sheet has no profile '{profileName}'; it has {string.Join(", ", rules.Profiles.Select(candidate => $"'{candidate.Name}'"))}.");

        SheetExtractionEngine.SheetExtractionReport extract = workbook.Apply(
            new SheetExtractionEngine.SheetExtractionOperation(ExtractionOptions(profile.Extract, rules.Sheets)));
        ConversionStatistics? values = profile.Values is { } scope
            ? workbook.Apply(new FormulaRemovalEngine.FormulaRemovalOperation(
                FormulaRemovalOptions.Create(scope.StartRow, scope.ExcludedSheetNamePatterns)))
            : null;
        StyleCleanupEngine.StyleCleanupReport? styles = profile.CleansStyles
            ? workbook.Apply(new StyleCleanupEngine.StyleCleanupOperation())
            : null;

        // Two steps can say the same thing, such as that the workbook calculates manually.
        IEnumerable<string> warnings = extract.Warnings
            .Concat(values?.Warnings ?? [])
            .Concat(styles?.Warnings ?? [])
            .Distinct(StringComparer.Ordinal);
        return new ProfileRunReport(
            new ProfileRunChanges(
                profileName,
                extract.Changes,
                values is null
                    ? null
                    : new ProfileValuesChanges(
                        values.RemovedFormulaCount,
                        values.RemovedTableFormulaDefinitionCount,
                        values.ProcessedSheetCount,
                        values.ExcludedSheetCount),
                styles?.Changes)
            {
                RemovedMetadata = request.KeepMetadata ? [] : workbook.Apply(new MetadataOperation()),
            },
            [.. warnings]);
    }

    private static IReadOnlyList<CleaningProfile> List(string workbookPath, WorkbookFormat format, CancellationToken cancellationToken)
    {
        WorkbookRules rules = RuleSheetReader.Read(workbookPath, format, cancellationToken);

        // The choice extraction makes first, so a profile that names a missing sheet is found here
        // and not on the day it runs.
        foreach (CleaningProfile profile in rules.Profiles)
        {
            try
            {
                SheetExtractionOptions options = ExtractionOptions(profile.Extract, rules.Sheets);
                _ = SheetSelection.Choose(rules.Sheets, options.SheetNames, options.KeptRanges);
            }
            catch (WorkbookFailureException exception)
            {
                throw new UnusableProfileException(exception.Kind, profile.Name, exception.Message);
            }
        }

        return rules.Profiles;
    }

    private static SheetExtractionOptions ExtractionOptions(ProfileExtractRules rules, IReadOnlyList<WorkbookSheet> sheets)
    {
        string[] names = [.. rules.Sheets, .. rules.Ranges.Select(range => range.Sheet)];
        if (names.Length == 0)
        {
            names = [.. sheets.Select(sheet => sheet.Name).Where(name => !RuleSheet.IsNamed(name))];
            if (names.Length == 0)
            {
                throw new RuleSheetException($"The workbook has no sheet besides '{RuleSheet.Name}', which every profile removes.");
            }
        }

        return new SheetExtractionOptions(
            Array.AsReadOnly(names),
            rules.Ranges.ToDictionary(range => range.Sheet, range => range.Range, StringComparer.OrdinalIgnoreCase).AsReadOnly(),
            rules.KeepVbaProject);
    }

    private sealed class MetadataOperation : IWorkbookOperation<IReadOnlyList<string>>
    {
        public IReadOnlyList<string> Transform(WorkbookFile file, CancellationToken cancellationToken)
        {
            List<string> removed = [.. MetadataCleaner.Clean(file.Path)];
            cancellationToken.ThrowIfCancellationRequested();
            (int names, bool path) = MetadataNames.Clean(file.Path, cancellationToken);
            if (path)
            {
                removed.Add("absPath");
            }

            if (names > 0)
            {
                removed.Add("wrn.*");
            }

            return removed.AsReadOnly();
        }

        public void Verify(WorkbookFile file, IReadOnlyList<string> changes, CancellationToken cancellationToken)
        {
            // The pipeline reopens the finished package before publication.
        }
    }

    private sealed record ProfileRunReport(ProfileRunChanges Changes, IReadOnlyList<string> Warnings);

    private sealed class UnusableProfileException(WorkbookFailureKind kind, string profile, string message)
        : WorkbookFailureException(kind, $"Profile '{profile}' cannot run: {message}");
}
