namespace XlClean.Core.Extract;

using System.Diagnostics.CodeAnalysis;

/// <summary>Describes one immutable batch of sheet extractions.</summary>
public sealed class SheetExtractionRequest
{
    private readonly IReadOnlyDictionary<string, CellArea> keptRanges = new Dictionary<string, CellArea>().AsReadOnly();

    /// <summary>Initializes a new sheet-extraction request.</summary>
    /// <param name="inputPaths">Workbook paths to process in order.</param>
    /// <param name="outputDirectory">Directory in which outputs are created.</param>
    /// <param name="sheetNames">Worksheets to keep, matched as Excel compares names; every workbook must have all of them.</param>
    /// <exception cref="ArgumentException">
    /// An input path or sheet name is blank, either sequence is empty, a sheet is named twice
    /// (ignoring case), or the output directory is invalid.
    /// </exception>
    public SheetExtractionRequest(IEnumerable<string> inputPaths, string outputDirectory, IEnumerable<string> sheetNames)
    {
        ArgumentNullException.ThrowIfNull(inputPaths);
        ArgumentNullException.ThrowIfNull(sheetNames);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);

        string[] inputs = inputPaths.ToArray();
        if (inputs.Length == 0)
        {
            throw new ArgumentException("At least one input workbook is required.", nameof(inputPaths));
        }

        if (inputs.Any(string.IsNullOrWhiteSpace))
        {
            throw new ArgumentException("Input workbook paths cannot be blank.", nameof(inputPaths));
        }

        string[] sheets = sheetNames.ToArray();
        if (sheets.Length == 0)
        {
            throw new ArgumentException("At least one sheet to keep is required.", nameof(sheetNames));
        }

        if (sheets.Any(string.IsNullOrWhiteSpace))
        {
            throw new ArgumentException("Sheet names cannot be blank.", nameof(sheetNames));
        }

        HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
        foreach (string sheet in sheets)
        {
            if (!seen.Add(sheet))
            {
                throw new ArgumentException(DuplicateSheetMessage(sheet), nameof(sheetNames));
            }
        }

        InputPaths = Array.AsReadOnly(inputs);
        OutputDirectory = Path.GetFullPath(outputDirectory);
        SheetNames = Array.AsReadOnly(sheets);
    }

    /// <summary>Gets the workbook paths to process in order.</summary>
    public IReadOnlyList<string> InputPaths { get; }

    /// <summary>Gets the destination directory.</summary>
    public string OutputDirectory { get; }

    /// <summary>Gets the worksheets to keep, as requested, including the limited ones.</summary>
    public IReadOnlyList<string> SheetNames { get; }

    /// <summary>
    /// Gets the kept range of each limited sheet, by sheet name; empty by default, which keeps every
    /// cell of every kept sheet. Cells outside a sheet's range are deleted, and a kept formula
    /// that may read one becomes its saved value.
    /// </summary>
    /// <exception cref="ArgumentException">
    /// A range is null, or names a sheet that <see cref="SheetNames"/> lacks or that another range
    /// names, compared as Excel compares names.
    /// </exception>
    public IReadOnlyDictionary<string, CellArea> KeptRanges
    {
        get => keptRanges;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            Dictionary<string, CellArea> ranges = new(StringComparer.OrdinalIgnoreCase);
            foreach ((string sheet, CellArea range) in value)
            {
                if (range is null)
                {
                    throw new ArgumentException($"The range for sheet '{sheet}' is null.", nameof(value));
                }

                if (!SheetNames.Contains(sheet, StringComparer.OrdinalIgnoreCase))
                {
                    throw new ArgumentException($"A range is given for sheet '{sheet}', which is not a sheet to keep.", nameof(value));
                }

                if (!ranges.TryAdd(sheet, range))
                {
                    throw new ArgumentException(DuplicateSheetMessage(sheet), nameof(value));
                }
            }

            keptRanges = ranges.AsReadOnly();
        }
    }

    /// <summary>
    /// Gets a value indicating whether each output keeps its source's VBA project unchanged.
    /// By default the project is removed, because it is not rewritten: it can name removed sheets
    /// and carry code the owner did not mean to share.
    /// </summary>
    public bool KeepVbaProject { get; init; }

    /// <summary>The message for a sheet named twice, shared with the command line.</summary>
    public static string DuplicateSheetMessage(string sheetName) => $"Sheet '{sheetName}' was named more than once.";
}

/// <summary>What a sheet extraction changed in one published workbook.</summary>
/// <param name="KeptSheets">The kept sheets, in workbook order, with their workbook spelling.</param>
/// <param name="RemovedSheets">Every other sheet, in workbook order.</param>
/// <param name="FrozenFormulas">Cell formulas replaced by their saved values.</param>
/// <param name="RemovedDefinedNames">Defined names deleted because they read what was removed.</param>
/// <param name="RemovedExternalLinks">Links to other workbooks removed.</param>
/// <param name="RemovedTableFormulaDefinitions">
/// Table calculated-column and totals-row formula definitions removed because they read what was
/// removed.
/// </param>
/// <param name="RemovedVbaProject">Whether the source had a VBA project and the output does not.</param>
public sealed record SheetExtractionChanges(
    IReadOnlyList<string> KeptSheets,
    IReadOnlyList<string> RemovedSheets,
    int FrozenFormulas,
    int RemovedDefinedNames,
    int RemovedExternalLinks,
    int RemovedTableFormulaDefinitions,
    bool RemovedVbaProject)
{
    /// <summary>Gets the limited sheets, in workbook order with their workbook spelling, and their kept ranges.</summary>
    public IReadOnlyList<SheetRange> KeptRanges { get; init; } = [];

    /// <summary>Gets the number of cells deleted from kept sheets because they lie outside a kept range.</summary>
    public int RemovedCells { get; init; }
}

/// <summary>A limited sheet and its kept range.</summary>
/// <param name="Sheet">The sheet name: the workbook's spelling in a result, as written in a request.</param>
/// <param name="Range">The cells the sheet keeps.</param>
public sealed record SheetRange(string Sheet, CellArea Range)
{
    /// <summary>
    /// Reads <c>Sheet!A1:F200</c>, as the command line and a profile take it. The text splits at
    /// its last '!', because a sheet name may contain one and an area cannot.
    /// </summary>
    /// <param name="text">The sheet and area as written.</param>
    /// <param name="range">The sheet and its range; null when the text is not one.</param>
    /// <param name="error">What is wrong with the text; null when it is a range.</param>
    public static bool TryParse(string text, [NotNullWhen(true)] out SheetRange? range, [NotNullWhen(false)] out string? error)
    {
        ArgumentNullException.ThrowIfNull(text);
        range = null;
        int separator = text.LastIndexOf('!');
        if (separator <= 0 || string.IsNullOrWhiteSpace(text[..separator]))
        {
            error = $"Range '{text}' must be written as <sheet>!<area>, such as Data!A1:F200.";
            return false;
        }

        if (!CellArea.TryParse(text[(separator + 1)..], out CellArea? area))
        {
            error = $"Range '{text}' does not end in an area such as A1, A1:F200, A:C, or 1:10.";
            return false;
        }

        range = new SheetRange(text[..separator], area);
        error = null;
        return true;
    }
}

/// <summary>What sheet extraction does to one workbook, whatever batch or chain it runs in.</summary>
/// <param name="SheetNames">Every worksheet to keep, including the limited ones.</param>
/// <param name="KeptRanges">The kept range of each limited sheet, by a name that <paramref name="SheetNames"/> has.</param>
internal sealed record SheetExtractionOptions(
    IReadOnlyList<string> SheetNames,
    IReadOnlyDictionary<string, CellArea> KeptRanges,
    bool KeepVbaProject);

/// <summary>The observable outcome for one input workbook.</summary>
/// <param name="Changes">What changed; null exactly when the workbook failed.</param>
public sealed record SheetExtractionFileResult(
    string InputPath,
    string? OutputPath,
    WorkbookFailureKind FailureKind,
    string? ErrorMessage,
    SheetExtractionChanges? Changes,
    IReadOnlyList<string> Warnings)
{
    /// <summary>Gets a value indicating whether a complete output was published.</summary>
    public bool Succeeded => FailureKind == WorkbookFailureKind.None;
}

/// <summary>Summarizes a completed batch while retaining every per-file result.</summary>
public sealed class SheetExtractionBatchResult
{
    /// <summary>Initializes a batch result.</summary>
    /// <param name="files">Results in the same order as the request.</param>
    public SheetExtractionBatchResult(IEnumerable<SheetExtractionFileResult> files)
    {
        ArgumentNullException.ThrowIfNull(files);
        Files = Array.AsReadOnly(files.ToArray());
    }

    /// <summary>Gets all per-file outcomes in request order.</summary>
    public IReadOnlyList<SheetExtractionFileResult> Files { get; }

    /// <summary>Gets the number of published outputs.</summary>
    public int SucceededCount => Files.Count(file => file.Succeeded);

    /// <summary>Gets the number of failed inputs.</summary>
    public int FailedCount => Files.Count - SucceededCount;
}

/// <summary>Reports cancellation while retaining results for files that finished before it.</summary>
[SuppressMessage(
    "Design",
    "CA1032:Implement standard exception constructors",
    Justification = "Only the engine creates this result-carrying cancellation exception.")]
public sealed class SheetExtractionCanceledException : OperationCanceledException
{
    /// <summary>Initializes a cancellation result for a partially completed batch.</summary>
    /// <param name="completedResult">Files completed before cancellation was observed.</param>
    /// <param name="cancellationToken">The token that canceled the operation.</param>
    /// <param name="innerException">The cancellation exception raised inside the engine.</param>
    public SheetExtractionCanceledException(
        SheetExtractionBatchResult completedResult,
        CancellationToken cancellationToken,
        Exception? innerException = null)
        : base("The sheet-extraction batch was canceled.", innerException, cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(completedResult);
        CompletedResult = completedResult;
    }

    /// <summary>Gets the immutable results published before cancellation.</summary>
    public SheetExtractionBatchResult CompletedResult { get; }
}

/// <summary>
/// Produces a copy of each workbook that holds only the named worksheets. Formulas among the kept
/// sheets stay; a formula that reads anything that is no longer there becomes its saved value.
/// </summary>
/// <remarks>
/// The rules are in plans/extract.md. The safety guarantees belong to
/// <see cref="WorkbookBatchPipeline"/>; every output is also checked cell by cell against its
/// source, and its references re-read, before it is published.
/// </remarks>
public static class SheetExtractionEngine
{
    /// <summary>
    /// Phrase in the warning for formulas frozen because they call INDIRECT, whose first number
    /// is their count. Keep the phrases of all warnings stable; a front end may recognize them.
    /// </summary>
    public const string IndirectWarningPhrase = "because they call INDIRECT";

    /// <summary>
    /// Phrase in the warning for conditional formats, data validations, and other formulas outside
    /// the cells that call INDIRECT or another sheet-dependent function and were kept, whose first
    /// number is their count.
    /// </summary>
    public const string IndirectLocationWarningPhrase = "outside the cells call INDIRECT";

    /// <summary>
    /// Phrase in the warning for cell formulas frozen because they call a function the removed VBA
    /// project may define, whose first number is their count.
    /// </summary>
    public const string UserFunctionWarningPhrase = "call functions from the removed VBA project were frozen";

    /// <summary>
    /// Phrase in the warning for conditional formats, data validations, and other formulas outside
    /// the cells that call a function the removed VBA project may define and were kept, whose first
    /// number is their count.
    /// </summary>
    public const string UserFunctionLocationWarningPhrase = "outside the cells call functions from the removed VBA project";

    /// <summary>Phrase in the warning for hyperlinks to removed sheets, whose first number is their count.</summary>
    public const string HyperlinkWarningPhrase = "point to removed sheets";

    /// <summary>
    /// Phrase in the warning for hyperlinks on kept cells to cells of kept sheets that were deleted
    /// because they lie outside a kept range, whose first number is their count.
    /// </summary>
    public const string HyperlinkOutsideRangeWarningPhrase = "point to cells outside the kept ranges";

    /// <summary>Phrase in the warning for a VBA project removed from the output, the default.</summary>
    public const string VbaProjectRemovedWarningPhrase = "VBA project was removed";

    /// <summary>Phrase in the warning for a VBA project kept on request while sheets were removed.</summary>
    public const string VbaProjectKeptWarningPhrase = "VBA project was kept unchanged";

    /// <summary>
    /// Phrase in the warning for shapes and controls on the kept sheets that run macros of a removed
    /// VBA project, whose first number is their count.
    /// </summary>
    public const string MacroCallerWarningPhrase = "no longer run their macros";

    /// <summary>Phrase in the warning for a custom ribbon whose callbacks a removed VBA project answered.</summary>
    public const string CustomUiWarningPhrase = "custom ribbon";

    /// <summary>The package relationship to the thumbnail picture, in both formats.</summary>
    internal const string ThumbnailRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";

    /// <summary>Extracts sheets from all requested workbooks sequentially on a worker thread.</summary>
    /// <param name="request">Immutable inputs.</param>
    /// <param name="progress">Optional coarse progress sink.</param>
    /// <param name="cancellationToken">Stops before publication and removes temporary files.</param>
    /// <returns>One explicit result for every requested input path.</returns>
    /// <exception cref="IOException">The output directory cannot be created or resolved.</exception>
    /// <exception cref="UnauthorizedAccessException">The output directory cannot be accessed.</exception>
    /// <exception cref="SheetExtractionCanceledException">
    /// Cancellation was observed after the batch started. The exception retains completed results.
    /// </exception>
    /// <exception cref="OperationCanceledException">Cancellation prevented the worker from starting.</exception>
    public static Task<SheetExtractionBatchResult> ExtractAsync(
        SheetExtractionRequest request,
        IProgress<WorkbookProgress>? progress = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(request);

        return Task.Run(
            () =>
            {
                try
                {
                    return ToBatchResult(WorkbookBatchPipeline.Run(
                        request.InputPaths,
                        request.OutputDirectory,
                        "_시트추출",
                        new SheetExtractionOperation(new SheetExtractionOptions(request.SheetNames, request.KeptRanges, request.KeepVbaProject)),
                        progress,
                        cancellationToken));
                }
                catch (WorkbookBatchCanceledException<SheetExtractionReport> exception)
                {
                    throw new SheetExtractionCanceledException(
                        ToBatchResult(exception.Completed),
                        exception.CancellationToken,
                        exception.InnerException);
                }
            },
            cancellationToken);
    }

    internal static string IndirectWarning(int count) =>
        $"{count} formulas were replaced by their saved values {IndirectWarningPhrase}, whose target cannot be checked.";

    internal static string IndirectLocationWarning(int count) =>
        $"{count} formulas {IndirectLocationWarningPhrase} or another function that depends on the set of sheets; " +
        "they were kept, and their targets were not checked.";

    internal static string UserFunctionWarning(int count) =>
        $"{count} formulas that {UserFunctionWarningPhrase}.";

    internal static string UserFunctionLocationWarning(int count) =>
        $"{count} formulas {UserFunctionLocationWarningPhrase}; they were kept and show errors when Excel recalculates.";

    internal static string HyperlinkWarning(int count) =>
        $"{count} hyperlinks {HyperlinkWarningPhrase} and no longer lead anywhere.";

    internal static string HyperlinkOutsideRangeWarning(int count) =>
        $"{count} hyperlinks {HyperlinkOutsideRangeWarningPhrase}, which were deleted, so they lead to empty cells.";

    internal static string VbaProjectRemovedWarning() =>
        $"The {VbaProjectRemovedWarningPhrase}; use the keep-vba option to keep it.";

    internal static string VbaProjectKeptWarning() =>
        $"The {VbaProjectKeptWarningPhrase} and its code was not checked; macros that refer to removed sheets will fail.";

    internal static string MacroCallerWarning(int count) =>
        $"{count} shapes or controls on the kept sheets {MacroCallerWarningPhrase}, which were in the removed VBA project.";

    internal static string CustomUiWarning() =>
        $"The workbook's {CustomUiWarningPhrase} was kept, but its buttons that call macros no longer work without the removed VBA project.";

    /// <summary>
    /// Deletes the package thumbnail, which pictures the source's first sheet, a removed one
    /// perhaps; the part goes with the unreachable-part cleanup.
    /// </summary>
    internal static void DeleteThumbnail(System.IO.Packaging.Package package)
    {
        foreach (System.IO.Packaging.PackageRelationship thumbnail in package.GetRelationshipsByType(ThumbnailRelationship).ToArray())
        {
            package.DeleteRelationship(thumbnail.Id);
        }
    }

    private static SheetExtractionBatchResult ToBatchResult(IReadOnlyList<WorkbookFileOutcome<SheetExtractionReport>> outcomes) =>
        new(outcomes.Select(outcome => new SheetExtractionFileResult(
            outcome.InputPath,
            outcome.OutputPath,
            outcome.FailureKind,
            outcome.ErrorMessage,
            outcome.Changes?.Changes,
            [.. outcome.Changes?.Warnings ?? [], .. outcome.OutputWarnings])));

    /// <summary>What a verifier found, for the engine to compare with what the transform reported.</summary>
    /// <param name="RemovedVbaProject">Whether the source had a VBA project that the output no longer has.</param>
    /// <param name="KeptRanges">The limited sheets, in workbook order with their workbook spelling, and their ranges.</param>
    /// <param name="RemovedCells">The source cells of kept sheets that the output does not have.</param>
    internal sealed record ExtractVerification(bool RemovedVbaProject, IReadOnlyList<SheetRange> KeptRanges, int RemovedCells);

    /// <summary>What the operation reports for a published workbook.</summary>
    /// <param name="IndirectLocations">
    /// Kept formulas outside the cells (conditional formats, data validations, and the like) that
    /// call INDIRECT or another sheet-dependent function; they stay, so their targets are not checked.
    /// </param>
    /// <param name="UserFunctionLocations">
    /// Kept formulas outside the cells that call a function the removed VBA project may define;
    /// they cannot be frozen, so they stay.
    /// </param>
    internal sealed record SheetExtractionReport(
        SheetExtractionChanges Changes,
        IReadOnlyList<string> Warnings,
        int IndirectLocations = 0,
        int UserFunctionLocations = 0);

    /// <summary>
    /// Sheet extraction as a pipeline operation. The selection and taint model, the request and
    /// result types, and this dispatch are format-independent; each format supplies a transform
    /// and a verifier.
    /// </summary>
    internal sealed class SheetExtractionOperation(SheetExtractionOptions options)
        : IWorkbookOperation<SheetExtractionReport>
    {
        public SheetExtractionReport Transform(WorkbookFile file, CancellationToken cancellationToken)
        {
            SheetExtractionReport report = file.Format == WorkbookFormat.Binary
                ? XlsbSheetExtractor.Transform(file, options.SheetNames, options.KeptRanges, options.KeepVbaProject, cancellationToken)
                : OpenXmlWorkbook.DescribingMalformedPackage(() => OpenXmlSheetExtractor.Transform(
                    file,
                    options.SheetNames,
                    options.KeptRanges,
                    options.KeepVbaProject,
                    cancellationToken));
            List<string> warnings = [.. report.Warnings];
            if (report.IndirectLocations > 0)
            {
                warnings.Add(IndirectLocationWarning(report.IndirectLocations));
            }

            if (report.UserFunctionLocations > 0)
            {
                warnings.Add(UserFunctionLocationWarning(report.UserFunctionLocations));
            }

            return report with { Warnings = warnings.AsReadOnly() };
        }

        public void Verify(WorkbookFile file, SheetExtractionReport changes, CancellationToken cancellationToken)
        {
            ExtractVerification verified = file.Format == WorkbookFormat.Binary
                ? XlsbExtractVerifier.Verify(
                    file.SourcePath,
                    file.Path,
                    options.SheetNames,
                    options.KeptRanges,
                    options.KeepVbaProject,
                    changes.Changes,
                    cancellationToken)
                : OpenXmlWorkbook.DescribingMalformedPackage(() => OpenXmlExtractVerifier.Verify(
                    file.SourcePath,
                    file.Path,
                    options.SheetNames,
                    options.KeptRanges,
                    options.KeepVbaProject,
                    cancellationToken));

            // The JSON result reports these, so they are checked like the counts the verifiers check.
            if (verified.RemovedVbaProject != changes.Changes.RemovedVbaProject)
            {
                throw new ExtractVerificationException(
                    $"The VBA project was {(verified.RemovedVbaProject ? string.Empty : "not ")}removed, but the extraction reported otherwise.");
            }

            if (!verified.KeptRanges.SequenceEqual(changes.Changes.KeptRanges))
            {
                throw new ExtractVerificationException("The extraction reported other kept ranges than the request and the workbook give.");
            }

            if (verified.RemovedCells != changes.Changes.RemovedCells)
            {
                throw new ExtractVerificationException(
                    $"{verified.RemovedCells} source cells are missing from the output, but the extraction reported {changes.Changes.RemovedCells}.");
            }
        }
    }
}
