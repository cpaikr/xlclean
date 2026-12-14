namespace XlClean.Core.Tests;

using System.Globalization;
using System.IO.Packaging;
using System.Text.RegularExpressions;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.ExtractTestWorkbook;

/// <summary>
/// The verifier must accept the engine's output for a limited sheet and reject each change to it
/// that "Verification before publish" in plans/extract-range.md forbids.
/// </summary>
[TestClass]
public sealed class OpenXmlExtractRangeVerifierTests
{
    private static readonly string[] KeptSheets = ["Data", "Other"];

    private static readonly Dictionary<string, CellArea> KeptRanges = new() { ["Data"] = CellArea.Parse("B2:D5") };

    private string testDirectory = null!;
    private string source = null!;
    private string output = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(testDirectory);
        source = Path.Combine(testDirectory, "Source.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Data",
                """<row r="1"><c r="A1"><v>1</v></c></row>""" +
                """<row r="2" spans="1:6"><c r="A2"><v>5</v></c><c r="B2"><v>10</v></c><c r="C2"><f>B2*2</f><v>20</v></c><c r="D2"><f>A2+1</f><v>6</v></c></row>""" +
                """<row r="3"><c r="B3"><f t="shared" ref="B3:C3" si="0">B2+1</f><v>11</v></c><c r="C3"><f t="shared" si="0"/><v>21</v></c></row>""" +
                """<row r="5"><c r="B5"><f t="array" ref="B5:B6">C2:C3</f><v>20</v></c></row>""" +
                """<row r="6"><c r="B6"><v>21</v></c></row>""",
                """<mergeCells count="2"><mergeCell ref="B2:C2"/><mergeCell ref="E7:F8"/></mergeCells>""" +
                """<conditionalFormatting sqref="B2"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>""" +
                """<conditionalFormatting sqref="F8"><cfRule type="cellIs" priority="2" operator="greaterThan"><formula>2</formula></cfRule></conditionalFormatting>""" +
                """<hyperlinks><hyperlink ref="B2" location="Other!A1" display="go"/><hyperlink ref="F8" r:id="rIdGone"/></hyperlinks>""",
                before: """<dimension ref="A1:F8"/>""")
            .Sheet("Other", """<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>Data!B2</f><v>10</v></c></row>""")
            .Save(source);
        using (Package package = Package.Open(source, FileMode.Open, FileAccess.ReadWrite))
        {
            package.GetPart(new Uri(WorksheetUri(0), UriKind.Relative))
                .CreateRelationship(new Uri("https://example.com/", UriKind.Absolute), TargetMode.External, RelationshipNamespace + "/hyperlink", "rIdGone");
        }

        SheetExtractionFileResult result = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([source], Path.Combine(testDirectory, "out"), KeptSheets) { KeptRanges = KeptRanges })
            .GetAwaiter()
            .GetResult()
            .Files
            .Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(3, result.Changes!.RemovedCells);
        output = Path.Combine(testDirectory, "Output.xlsx");
        File.Copy(result.OutputPath!, output);
    }

    [TestCleanup]
    public void Cleanup()
    {
        if (Directory.Exists(testDirectory))
        {
            Directory.Delete(testDirectory, recursive: true);
        }
    }

    [TestMethod]
    public void AcceptsTheEngineOutputAndCountsTheCellsItRemoved()
    {
        SheetExtractionEngine.ExtractVerification verification = Verify(KeptRanges);

        Assert.AreEqual(3, verification.RemovedCells);
        Assert.AreEqual("Data=B2:D5", string.Join(',', verification.KeptRanges.Select(range => $"{range.Sheet}={range.Range}")));
        Assert.IsFalse(verification.RemovedVbaProject);
    }

    [TestMethod]
    public void RejectsARowOutsideTheRange()
    {
        Edit(WorksheetUri(0), "</sheetData>", """<row r="9"><c r="B9"><v>1</v></c></row></sheetData>""");

        AssertRejected("has row 9");
    }

    [TestMethod]
    public void RejectsACellOutsideTheRange()
    {
        Edit(WorksheetUri(0), """<c r="B2">""", """<c r="A2"><v>5</v></c><c r="B2">""");

        AssertRejected("does not keep exactly the cells of row 2");
    }

    [TestMethod]
    public void RejectsALostCellInsideTheRange()
    {
        Edit(WorksheetUri(0), """<c r="C2"><f>B2*2</f><v>20</v></c>""", string.Empty);

        AssertRejected("row 2");
    }

    [TestMethod]
    public void RejectsALostRowInsideTheRange()
    {
        Edit(WorksheetUri(0), """<row r="3"><c r="B3"><f t="shared" ref="B3:C3" si="0">B2+1</f><v>11</v></c><c r="C3"><f t="shared" si="0" /><v>21</v></c></row>""", string.Empty);

        AssertRejected("lost row 3");
    }

    [TestMethod]
    public void RejectsAChangedRow()
    {
        Edit(WorksheetUri(0), """<row r="2">""", """<row r="2" hidden="1">""");

        AssertRejected("changed the attributes of row 2");
    }

    [TestMethod]
    public void RejectsADimensionThatIsNotTheExtentOfTheCellsLeft()
    {
        Edit(WorksheetUri(0), """<dimension ref="B2:D5" />""", """<dimension ref="A1:F8" />""");

        AssertRejected("dimension");
    }

    [TestMethod]
    public void RejectsAMergedCellOutsideTheRange()
    {
        Edit(WorksheetUri(0), """<mergeCells count="1"><mergeCell ref="B2:C2" /></mergeCells>""", """<mergeCells count="2"><mergeCell ref="B2:C2" /><mergeCell ref="E7:F8" /></mergeCells>""");

        AssertRejected("not fully inside its kept range");
    }

    [TestMethod]
    public void RejectsALostMergedCellInsideTheRange()
    {
        Edit(WorksheetUri(0), """<mergeCells count="1"><mergeCell ref="B2:C2" /></mergeCells>""", string.Empty);

        AssertRejected("lost its 'mergeCells'");
    }

    [TestMethod]
    public void RejectsAConditionalFormatMovedOutsideTheRange()
    {
        Edit(WorksheetUri(0), """<conditionalFormatting sqref="B2">""", """<conditionalFormatting sqref="F8">""");

        AssertRejected("lost a conditional format");
    }

    [TestMethod]
    public void RejectsAKeptFormulaThatReadsOutsideTheRange()
    {
        Edit(WorksheetUri(0), """<c r="D2"><v>6</v></c>""", """<c r="D2"><f>A2+1</f><v>6</v></c>""");

        AssertRejected("a cell outside a kept range");
    }

    [TestMethod]
    public void RejectsAKeptArrayFormulaThatReachesOutsideTheRange()
    {
        Edit(WorksheetUri(0), """<c r="B5"><v>20</v></c>""", """<c r="B5"><f t="array" ref="B5:B6">C2:C3</f><v>20</v></c>""");

        AssertRejected("not fully inside the kept range");
    }

    [TestMethod]
    public void RejectsACellSharingAFormulaFromOutsideItsMastersRange()
    {
        // Changed in the source too, so the cell comparison sees no difference: C3 now shares a
        // formula whose master covers only B3.
        ReplacePart(source, WorksheetUri(0), ReadPart(source, WorksheetUri(0)).Replace("ref=\"B3:C3\"", "ref=\"B3\"", StringComparison.Ordinal));
        Edit(WorksheetUri(0), "ref=\"B3:C3\"", "ref=\"B3\"");

        AssertRejected("cell 'C3' shares formula 0 but lies outside the range its definition covers");
    }

    [TestMethod]
    public void RejectsSheetDataContentThatIsNotARow()
    {
        Edit(WorksheetUri(0), "</sheetData>", "<extLst /></sheetData>");

        AssertRejected("has 'extLst' in its sheetData, which is not a row");
    }

    [TestMethod]
    public void RejectsRowContentThatIsNotACell()
    {
        Edit(WorksheetUri(0), """<c r="B2">""", """<extLst /><c r="B2">""");

        AssertRejected("has 'extLst' in row 2, which is not a cell");
    }

    [TestMethod]
    public void RejectsASecondSheetData()
    {
        Edit(WorksheetUri(0), "</sheetData>", "</sheetData><sheetData />");

        AssertRejected("has 2 sheetData elements, not one");
    }

    [TestMethod]
    public void RejectsALimitedSheetWithoutSheetData()
    {
        // No cell of the source is inside C3:D4, so no row comparison would notice.
        string emptySource = Path.Combine(testDirectory, "Empty.xlsx");
        new ExtractTestWorkbook().Sheet("Data", """<row r="1"><c r="A1"><v>1</v></c></row>""").Save(emptySource);
        Dictionary<string, CellArea> ranges = new() { ["Data"] = CellArea.Parse("C3:D4") };
        SheetExtractionFileResult result = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([emptySource], Path.Combine(testDirectory, "empty-out"), ["Data"]) { KeptRanges = ranges })
            .GetAwaiter()
            .GetResult()
            .Files
            .Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        string emptyOutput = Path.Combine(testDirectory, "EmptyOutput.xlsx");
        File.Copy(result.OutputPath!, emptyOutput);
        string xml = ReadPart(emptyOutput, WorksheetUri(0));
        string withoutSheetData = Regex.Replace(xml, "<sheetData ?/>|<sheetData></sheetData>", string.Empty);
        Assert.AreNotEqual(xml, withoutSheetData, xml);
        ReplacePart(emptyOutput, WorksheetUri(0), withoutSheetData);

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(emptySource, emptyOutput, ["Data"], ranges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "has 0 sheetData elements, not one");
    }

    [TestMethod]
    public void RejectsTheKeptRelationshipOfADroppedHyperlink()
    {
        using (Package package = Package.Open(output, FileMode.Open, FileAccess.ReadWrite))
        {
            PackagePart sheet = package.GetPart(new Uri(WorksheetUri(0), UriKind.Relative));
            Assert.IsFalse(sheet.RelationshipExists("rIdGone"));
            sheet.CreateRelationship(new Uri("https://example.com/", UriKind.Absolute), TargetMode.External, RelationshipNamespace + "/hyperlink", "rIdGone");
        }

        AssertRejected("Relationship 'rIdGone' of a hyperlink wholly outside");
    }

    [TestMethod]
    public void RejectsContentALimitedSheetCannotHave()
    {
        Edit(WorksheetUri(0), "</worksheet>", """<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"/></customSheetViews></worksheet>""");

        AssertRejected("gained 'customSheetViews'");
    }

    [TestMethod]
    public void RejectsOutputCheckedAgainstAnotherRange()
    {
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => Verify(new Dictionary<string, CellArea> { ["Data"] = CellArea.Parse("B2:C5") }));

        StringAssert.Contains(exception.Message, "Data");
    }

    [TestMethod]
    public void RejectsARangeForASheetTheOutputDoesNotKeep()
    {
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => Verify(new Dictionary<string, CellArea> { ["Data"] = CellArea.Parse("B2:D5"), ["Gone"] = CellArea.Parse("A1") }));

        StringAssert.Contains(exception.Message, "A range is given for sheet 'Gone', which the output does not keep");
    }

    [TestMethod]
    public void RejectsASpillUserKeptAfterAnArrayAnchorWasDeleted()
    {
        // The array at A4:B6 is anchored outside B2:D5 but reaches into it, so deleting its anchor
        // counts as freezing it, and the engine freezes every kept formula that uses the spill
        // operator. The output gets one back, unchanged from the source.
        string arraySource = Path.Combine(testDirectory, "Array.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Data",
                """<row r="2"><c r="B2"><v>1</v></c><c r="C2"><v>2</v></c></row>""" +
                """<row r="4"><c r="A4"><f t="array" ref="A4:B6">B2:C4</f><v>1</v></c><c r="C4"><f>SUM(_xlfn.ANCHORARRAY(C2))</f><v>1</v></c></row>""")
            .Sheet("Other", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Save(arraySource);
        SheetExtractionFileResult result = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([arraySource], Path.Combine(testDirectory, "array-out"), KeptSheets) { KeptRanges = KeptRanges })
            .GetAwaiter()
            .GetResult()
            .Files
            .Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.FrozenFormulas);
        string arrayOutput = Path.Combine(testDirectory, "ArrayOutput.xlsx");
        File.Copy(result.OutputPath!, arrayOutput);
        string xml = ReadPart(arrayOutput, WorksheetUri(0));
        Assert.Contains("""<c r="C4"><v>1</v></c>""", xml, xml);
        ReplacePart(arrayOutput, WorksheetUri(0), xml.Replace("""<c r="C4"><v>1</v></c>""", """<c r="C4"><f>SUM(_xlfn.ANCHORARRAY(C2))</f><v>1</v></c>""", StringComparison.Ordinal));

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(arraySource, arrayOutput, KeptSheets, KeptRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "uses the spill operator, but an array formula was frozen");
    }

    private SheetExtractionEngine.ExtractVerification Verify(IReadOnlyDictionary<string, CellArea> ranges) =>
        OpenXmlExtractVerifier.Verify(source, output, KeptSheets, ranges, keepVbaProject: false, CancellationToken.None);

    private void AssertRejected(string messagePart)
    {
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(() => Verify(KeptRanges));
        StringAssert.Contains(exception.Message, messagePart);
    }

    private void Edit(string uri, string oldText, string newText)
    {
        string xml = ReadPart(output, uri);
        Assert.Contains(oldText, xml, $"Part '{uri}' does not contain '{oldText}':{Environment.NewLine}{xml}");
        ReplacePart(output, uri, xml.Replace(oldText, newText, StringComparison.Ordinal));
    }
}
