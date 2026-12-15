namespace XlClean.App;

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using XlClean.Core;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;

/// <summary>
/// Produces bounded, recovery-oriented Korean summaries for the native app.
/// </summary>
internal static partial class BatchSummaryFormatter
{
    internal const int DefaultDetailLimit = 8;
    private const int MaximumDetailLimit = 50;
    private const int MaximumMessageLength = 160;
    private const int MaximumPathLength = 160;

    /// <summary>
    /// Formats a completed or canceled batch for a native summary dialog.
    /// </summary>
    /// <param name="result">Completed per-file results, including partial cancellation results.</param>
    /// <param name="canceled">Whether the batch ended through cancellation.</param>
    /// <param name="outputDirectory">The selected output directory.</param>
    /// <param name="detailLimit">Maximum detail entries shown across all sections.</param>
    /// <returns>A concise Korean plain-text summary.</returns>
    internal static string Format(
        DesktopBatchResult result,
        bool canceled,
        string outputDirectory,
        int detailLimit = DefaultDetailLimit)
    {
        ArgumentNullException.ThrowIfNull(result);
        if (detailLimit is < 1 or > MaximumDetailLimit)
        {
            throw new ArgumentOutOfRangeException(
                nameof(detailLimit),
                detailLimit,
                $"Detail limit must be between 1 and {MaximumDetailLimit}.");
        }

        StringBuilder summary = new();
        summary.Append(canceled ? "처리가 중지되었습니다." : "처리가 완료되었습니다.");
        summary.Append('\n');
        if (canceled)
        {
            summary.Append("중지 전 완료 ");
        }
        else
        {
            summary.Append("전체 ");
        }

        summary.Append(Invariant(result.Files.Count));
        summary.Append("개 · 성공 ");
        summary.Append(Invariant(result.SucceededCount));
        summary.Append("개 · 실패 ");
        summary.Append(Invariant(result.FailedCount));
        summary.Append('개');

        if (canceled)
        {
            summary.Append('\n');
            summary.Append("진행 중이던 파일은 저장되지 않았습니다.");
        }

        summary.Append('\n');
        summary.Append("출력 폴더: ");
        summary.Append(FormatOptionalPath(outputDirectory));

        int remainingDetails = detailLimit;
        AppendFailures(summary, result, ref remainingDetails);
        AppendWarnings(summary, result, ref remainingDetails);
        AppendPublishedOutputs(summary, result, ref remainingDetails);

        return summary.ToString();
    }

    private static void AppendPublishedOutputs(
        StringBuilder summary,
        DesktopBatchResult result,
        ref int remainingDetails)
    {
        if (result.SucceededCount == 0)
        {
            AppendSectionBreak(summary);
            summary.Append("저장된 파일이 없습니다.");
            return;
        }

        AppendSectionBreak(summary);
        summary.Append("저장된 파일");

        int shown = 0;
        foreach (DesktopFileResult file in result.Files)
        {
            if (!file.Succeeded || remainingDetails == 0)
            {
                continue;
            }

            summary.Append('\n');
            summary.Append("• ");
            summary.Append(FormatOptionalPath(file.OutputPath));
            if ((file.Extraction ?? file.Profile?.Extract) is { } extract)
            {
                summary.Append("\n  ");
                if (file.Profile is { } profile)
                {
                    summary.Append(CultureInfo.InvariantCulture, $"프로필 {FormatMessage(profile.Profile)} · ");
                }

                summary.Append(CultureInfo.InvariantCulture, $"시트 {extract.KeptSheets.Count}개 유지 · {extract.RemovedSheets.Count}개 삭제");
                if (extract.KeptRanges.Count > 0)
                {
                    summary.Append(CultureInfo.InvariantCulture, $" · 범위 밖 셀 {extract.RemovedCells}개 삭제");
                }

                long converted = (long)extract.FrozenFormulas + (file.Profile?.Values?.RemovedFormulaCount ?? 0);
                summary.Append(CultureInfo.InvariantCulture, $" · 수식 {converted}개 변환");
                if (file.Profile?.RemovedMetadata is { Count: > 0 } removed)
                {
                    summary.Append(CultureInfo.InvariantCulture, $" · 메타데이터 {removed.Count}종 삭제");
                }
            }

            if ((file.Changes ?? file.Profile?.Styles) is { } changes)
            {
                summary.Append('\n');
                summary.Append("  ");
                summary.Append(FormatStyleChanges(changes));
            }

            shown++;
            remainingDetails--;
        }

        AppendOmittedCount(summary, result.SucceededCount - shown);
    }

    private static void AppendFailures(
        StringBuilder summary,
        DesktopBatchResult result,
        ref int remainingDetails)
    {
        if (result.FailedCount == 0)
        {
            return;
        }

        AppendSectionBreak(summary);
        summary.Append("확인이 필요한 파일");

        int shown = 0;
        foreach (DesktopFileResult file in result.Files)
        {
            if (file.Succeeded || remainingDetails == 0)
            {
                continue;
            }

            summary.Append('\n');
            summary.Append("• ");
            summary.Append(FormatOptionalPath(file.InputPath));
            summary.Append(" — ");
            summary.Append(GetRecoveryGuidance(file.FailureKind, result.Operation));

            string detail = FormatMessage(file.ErrorMessage);
            if (detail.Length > 0)
            {
                summary.Append('\n');
                summary.Append("  세부 정보: ");
                summary.Append(detail);
            }

            shown++;
            remainingDetails--;
        }

        AppendOmittedCount(summary, result.FailedCount - shown);
    }

    private static void AppendWarnings(
        StringBuilder summary,
        DesktopBatchResult result,
        ref int remainingDetails)
    {
        long warningCount = 0;
        foreach (DesktopFileResult file in result.Files)
        {
            warningCount += file.Warnings.Count;
        }

        if (warningCount == 0)
        {
            return;
        }

        AppendSectionBreak(summary);
        summary.Append("주의 사항");

        int shown = 0;
        foreach (DesktopFileResult file in result.Files)
        {
            foreach (string warning in file.Warnings)
            {
                if (remainingDetails == 0)
                {
                    break;
                }

                summary.Append('\n');
                summary.Append("• ");
                summary.Append(FormatOptionalPath(file.InputPath));
                summary.Append(" — ");
                summary.Append(FormatWarning(warning));
                shown++;
                remainingDetails--;
            }
        }

        AppendOmittedCount(summary, warningCount - shown);
    }

    private static void AppendSectionBreak(StringBuilder summary)
    {
        summary.Append('\n');
        summary.Append('\n');
    }

    private static void AppendOmittedCount(StringBuilder summary, long omittedCount)
    {
        if (omittedCount <= 0)
        {
            return;
        }

        summary.Append('\n');
        summary.Append("• 그 외 ");
        summary.Append(omittedCount.ToString(CultureInfo.InvariantCulture));
        summary.Append('개');
    }

    private static string GetRecoveryGuidance(WorkbookFailureKind failureKind, DesktopOperation operation) =>
        failureKind switch
        {
            WorkbookFailureKind.InvalidInput when operation == DesktopOperation.Extract =>
                "파일 경로와 .xlsx/.xlsm/.xlsb 확장자를 확인하고 원본 파일에 지정한 시트가 모두 있는지 확인하세요.",
            WorkbookFailureKind.InvalidInput when operation == DesktopOperation.Profile =>
                "파일 경로와 .xlsx/.xlsm/.xlsb 확장자를 확인하고 _xlclean 시트에서 프로필 이름과 규칙을 확인하세요.",
            WorkbookFailureKind.InvalidInput =>
                "파일 경로와 .xlsx/.xlsm/.xlsb 확장자를 확인한 뒤 다시 추가하세요.",
            WorkbookFailureKind.MissingCachedValue =>
                "Excel에서 수식을 다시 계산하고 저장한 뒤 다시 시도하세요.",
            WorkbookFailureKind.FormulaRangeCrossesBoundary =>
                "시작 행을 1로 바꾸거나 수식 범위가 끝난 뒤의 행으로 조정하세요.",
            WorkbookFailureKind.InvalidWorkbook =>
                "파일이 Excel에서 정상적으로 열리는지 확인하고 다시 저장한 뒤 시도하세요.",
            WorkbookFailureKind.FileAccess =>
                "파일이 열려 있지 않은지와 파일·출력 폴더의 읽기/쓰기 권한을 확인하세요.",
            WorkbookFailureKind.Unexpected =>
                "다시 시도하고, 문제가 계속되면 아래 세부 정보를 기록해 주세요.",
            WorkbookFailureKind.UnsupportedWorkbookContent =>
                "이 파일에는 지원하지 않는 구성 요소가 있어 안전하게 처리할 수 없습니다. 원본을 그대로 사용하세요.",
            _ => "아래 세부 정보를 확인한 뒤 다시 시도하세요.",
        };

    private static string FormatStyleChanges(StyleCleanupChanges changes)
    {
        string text =
            $"셀 스타일 {Invariant(changes.CellStylesBefore)} → {Invariant(changes.CellStylesAfter)}개 · " +
            $"셀 서식 {Invariant(changes.CellFormatsBefore)} → {Invariant(changes.CellFormatsAfter)}개";
        return changes.MergedCellFormats > 0
            ? $"{text} · 같은 서식 {Invariant(changes.MergedCellFormats)}개 병합"
            : text;
    }

    // The engines word warnings in English for the CLI. The app explains in Korean the ones it
    // recognizes by the phrases the engines and RuleSheet publish (and the formula engine's
    // manual calculation wording), keeping the count the warning carries, and shows any other
    // warning as is. Matching uses the raw text because FormatMessage truncates.
    private static string FormatWarning(string? warning)
    {
        string raw = warning ?? string.Empty;
        if (raw.Contains("manual calculation", StringComparison.OrdinalIgnoreCase))
        {
            return "통합 문서가 수동 계산 모드입니다. 저장된 값이 최신인지 Excel에서 확인하세요.";
        }

        if (raw.Contains(StyleCleanupEngine.MacroStyleWarningPhrase, StringComparison.Ordinal))
        {
            return $"매크로가 있는 통합 문서에서 사용하지 않는 사용자 지정 셀 스타일{CountSuffix(raw, "를", "을")} 제거했습니다. " +
                "스타일 이름으로 서식을 적용하는 매크로가 있다면 동작을 확인하세요.";
        }

        if (raw.Contains(StyleCleanupEngine.FormatLimitWarningPhrase, StringComparison.Ordinal))
        {
            return $"정리한 뒤에도 셀 서식과 스타일 서식{CountSuffix(raw, "가", "이")} Excel 한도 " +
                $"{Invariant(StyleCleanupEngine.FormatRecordLimit)}개를 넘습니다. " +
                "'셀 서식이 너무 많습니다' 오류가 계속될 수 있습니다.";
        }

        if (raw.Contains(RuleSheet.KeptWarningPhrase, StringComparison.Ordinal))
        {
            return $"출력 파일에 정리 규칙을 적은 {RuleSheet.Name} 시트가 남아 있습니다. 다른 사람에게 보내기 전에 지우세요.";
        }

        if (raw.Contains(SheetExtractionEngine.VbaProjectRemovedWarningPhrase, StringComparison.Ordinal))
        {
            return "출력 파일에서 VBA 프로젝트를 삭제했습니다.";
        }

        if (raw.Contains(SheetExtractionEngine.VbaProjectKeptWarningPhrase, StringComparison.Ordinal))
        {
            return "VBA 프로젝트를 그대로 유지했습니다. 코드를 검사하지 않았으므로 삭제된 시트를 참조하는 매크로를 확인하세요.";
        }

        if (raw.Contains(SheetExtractionEngine.CustomUiWarningPhrase, StringComparison.Ordinal))
        {
            return "사용자 지정 리본은 남아 있지만 삭제된 VBA 매크로를 호출하는 단추는 작동하지 않습니다.";
        }

        foreach ((string phrase, string message) in CountedExtractionWarnings)
        {
            if (raw.Contains(phrase, StringComparison.Ordinal) && FirstNumber().Match(raw) is { Success: true } number)
            {
                return string.Format(CultureInfo.InvariantCulture, message, number.Value);
            }
        }

        string formatted = FormatMessage(raw);
        return formatted.Length == 0 ? "추가 확인이 필요합니다." : formatted;
    }

    private static readonly (string Phrase, string Message)[] CountedExtractionWarnings =
    [
        (SheetExtractionEngine.IndirectWarningPhrase, "INDIRECT의 참조 대상을 확인할 수 없어 수식 {0}개를 저장된 값으로 바꿨습니다."),
        (SheetExtractionEngine.IndirectLocationWarningPhrase, "INDIRECT 등 시트 구성에 의존하는 셀 외부 수식 {0}개를 유지했습니다. 참조 대상을 확인하세요."),
        (SheetExtractionEngine.UserFunctionWarningPhrase, "삭제된 VBA 함수를 호출하는 수식 {0}개를 저장된 값으로 바꿨습니다."),
        (SheetExtractionEngine.UserFunctionLocationWarningPhrase, "삭제된 VBA 함수를 호출하는 셀 외부 수식 {0}개가 남아 있어 다시 계산하면 오류가 발생합니다."),
        (SheetExtractionEngine.HyperlinkWarningPhrase, "하이퍼링크 {0}개가 삭제된 시트를 가리켜 작동하지 않습니다."),
        (SheetExtractionEngine.HyperlinkOutsideRangeWarningPhrase, "하이퍼링크 {0}개가 남긴 범위 밖의 빈 셀을 가리킵니다."),
        (SheetExtractionEngine.MacroCallerWarningPhrase, "도형이나 컨트롤 {0}개가 삭제된 매크로를 실행할 수 없습니다."),
    ];

    // " 2000개를" from the warning's first number, or the noun's own particle ("을") without one.
    private static string CountSuffix(string warning, string afterCount, string afterNoun)
    {
        Match number = FirstNumber().Match(warning);
        return number.Success ? $" {number.Value}개{afterCount}" : afterNoun;
    }

    [GeneratedRegex("[0-9]+", RegexOptions.CultureInvariant)]
    private static partial Regex FirstNumber();

    private static string FormatOptionalPath(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return "(경로 정보 없음)";
        }

        string singleLinePath = ReplaceLineBreaks(path.Trim());
        if (singleLinePath.Length <= MaximumPathLength)
        {
            return singleLinePath;
        }

        string fileName;
        try
        {
            fileName = Path.GetFileName(singleLinePath);
        }
        catch (ArgumentException)
        {
            fileName = string.Empty;
        }

        if (fileName.Length == 0 || fileName.Length >= MaximumPathLength - 1)
        {
            return Truncate(singleLinePath, MaximumPathLength);
        }

        int prefixLength = MaximumPathLength - fileName.Length - 1;
        return string.Concat(singleLinePath.AsSpan(0, prefixLength), "…", fileName);
    }

    private static string FormatMessage(string? message)
    {
        if (string.IsNullOrWhiteSpace(message))
        {
            return string.Empty;
        }

        StringBuilder singleLine = new(message.Length);
        bool previousWasWhitespace = false;
        foreach (char character in message.Trim())
        {
            if (char.IsWhiteSpace(character))
            {
                if (!previousWasWhitespace)
                {
                    singleLine.Append(' ');
                    previousWasWhitespace = true;
                }
            }
            else
            {
                singleLine.Append(character);
                previousWasWhitespace = false;
            }
        }

        return Truncate(singleLine.ToString(), MaximumMessageLength);
    }

    private static string ReplaceLineBreaks(string value) =>
        value.Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');

    private static string Truncate(string value, int maximumLength)
    {
        if (value.Length <= maximumLength)
        {
            return value;
        }

        int contentLength = maximumLength - 1;
        if (contentLength > 0 && char.IsHighSurrogate(value[contentLength - 1]))
        {
            contentLength--;
        }

        return string.Concat(value.AsSpan(0, contentLength), "…");
    }

    private static string Invariant(int value) =>
        value.ToString(CultureInfo.InvariantCulture);
}
