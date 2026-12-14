namespace XlClean.Core.Extract;

/// <summary>A file-level failure the extraction detected, with the kind to report.</summary>
internal sealed class ExtractFailureException(WorkbookFailureKind kind, string message)
    : WorkbookFailureException(kind, message)
{
    public static ExtractFailureException Unsupported(string message) =>
        new(WorkbookFailureKind.UnsupportedWorkbookContent, message);

    public static ExtractFailureException InvalidInput(string message) =>
        new(WorkbookFailureKind.InvalidInput, message);

    /// <summary>The failure for a workbook with a Power Pivot data model, in either format.</summary>
    public static ExtractFailureException DataModel() =>
        Unsupported("The workbook has a Power Pivot data model, which refers to sheets and tables in a form this tool does not rewrite.");
}

/// <summary>
/// The extracted workbook differs from its source in a way the extraction must not cause.
/// </summary>
internal sealed class ExtractVerificationException(string message)
    : WorkbookFailureException(
        WorkbookFailureKind.Unexpected,
        $"The extracted workbook failed verification, so nothing was published: {message}");
