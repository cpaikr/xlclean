namespace XlClean.Core.Tests;

using System.Globalization;
using System.IO.Packaging;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.ExtractTestWorkbook;

/// <summary>
/// The verifier must accept the engine's output and reject each kind of change it claims to
/// catch, so a broken transform cannot pass silently.
/// </summary>
[TestClass]
public sealed class OpenXmlExtractVerifierTests
{
    private const string TableUri = "/xl/tables/table1_1.xml";
    private const string GoneDrawingUri = "/xl/drawings/drawing1.xml";

    private static readonly string[] KeptSheets = ["Keep", "Keep2"];

    private string testDirectory = null!;
    private string source = null!;
    private string output = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(
            Path.GetTempPath(),
            "XlClean.Tests",
            Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(testDirectory);
        source = Path.Combine(testDirectory, "Source.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f>Gone!A1</f><v>10</v></c><c r="B1"><f>Keep2!A1</f><v>5</v></c><c r="C1" t="s"><v>0</v></c>""" +
                """<c r="D1"><f t="shared" ref="D1:D2" si="0">B1*2</f><v>10</v></c><c r="E1"><f>Fine+1</f><v>6</v></c><c r="F1"><f>INDIRECT("B1")</f><v>5</v></c></row>""" +
                """<row r="2"><c r="D2"><f t="shared" si="0"/><v>0</v></c></row>""",
                """<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Keep2!$A$1&gt;1</formula></cfRule></conditionalFormatting>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>10</v></c><c r="B1" t="s"><v>1</v></c></row>""", """<drawing r:id="rIdDrawing"/>""")
            .Sheet("Keep2", """<row r="1"><c r="A1"><v>5</v></c><c r="B1" t="s"><v>2</v></c></row>""")
            .Strings("kept", "secret", "other")
            .Names(
                """<definedName name="Fine">Keep2!$A$1</definedName><definedName name="Bad">Gone!$A$1</definedName>""" +
                """<definedName name="Span">SUM(Keep:Keep2!$A$1)</definedName><definedName name="GoneRows">ROWS(GoneTable)</definedName>""")
            .Table(
                "Keep",
                $"""<table xmlns="{Main}" id="1" name="T" displayName="T" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="A"><calculatedColumnFormula>Gone!A1</calculatedColumnFormula></tableColumn><tableColumn id="2" name="B"/></tableColumns></table>""")
            .Table(
                "Gone",
                $"""<table xmlns="{Main}" id="2" name="GoneTable" displayName="GoneTable" ref="A1:B2"><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>""")
            .SheetPart(
                "Gone",
                RelationshipNamespace + "/drawing",
                "application/vnd.openxmlformats-officedocument.drawing+xml",
                GoneDrawingUri,
                """<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>""",
                "rIdDrawing")
            .Save(source);

        SheetExtractionBatchResult batch = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([source], Path.Combine(testDirectory, "out"), KeptSheets))
            .GetAwaiter()
            .GetResult();
        SheetExtractionFileResult result = batch.Files.Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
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
    public void AcceptsTheEngineOutput() => Verify();

    [TestMethod]
    public void RejectsAChangedCellValue()
    {
        Edit(WorksheetUri(0), """<c r="B1"><f>Keep2!A1</f><v>5</v></c>""", """<c r="B1"><f>Keep2!A1</f><v>6</v></c>""");

        AssertRejected("'B1'");
    }

    [TestMethod]
    public void RejectsALostCell()
    {
        Edit(WorksheetUri(2), """<c r="A1"><v>5</v></c>""", string.Empty);

        AssertRejected("Keep2");
    }

    [TestMethod]
    public void RejectsAKeptFormulaThatReadsARemovedSheet()
    {
        Edit(WorksheetUri(0), """<c r="A1"><v>10</v></c>""", """<c r="A1"><f>Gone!A1</f><v>10</v></c>""");

        AssertRejected("reads a sheet or workbook the output does not have");
    }

    [TestMethod]
    public void RejectsAKeptIndirectFormula()
    {
        Edit(WorksheetUri(0), """<c r="F1"><v>5</v></c>""", """<c r="F1"><f>INDIRECT("B1")</f><v>5</v></c>""");

        AssertRejected("INDIRECT");
    }

    [TestMethod]
    public void RejectsAWronglyRemappedSharedString()
    {
        Edit(WorksheetUri(0), """<c r="C1" t="s"><v>0</v></c>""", """<c r="C1" t="s"><v>1</v></c>""");

        AssertRejected("shared string");
    }

    [TestMethod]
    public void RejectsALeftoverSharedString()
    {
        Edit(SharedStringsUri, "</sst>", "<si><t>secret</t></si></sst>");

        AssertRejected("strings no kept cell uses");
    }

    [TestMethod]
    public void RejectsARemovedSheetPartLeftBehind()
    {
        AddPart(WorksheetUri(1), "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", $"""<worksheet xmlns="{Main}"/>""");

        AssertRejected("removed sheet 'Gone'");
    }

    [TestMethod]
    public void RejectsAPartOnlyARemovedSheetReachedLeftBehind()
    {
        AddPart(GoneDrawingUri, "application/vnd.openxmlformats-officedocument.drawing+xml", ReadPart(source, GoneDrawingUri));

        AssertRejected("left behind");
    }

    [TestMethod]
    public void RejectsAnAddedPart()
    {
        AddPart("/xl/extra.xml", "application/xml", "<extra/>");

        AssertRejected("was added");
    }

    [TestMethod]
    public void RejectsAnUnrelatedPartThatChanged()
    {
        Edit("/xl/styles.xml", """<sz val="11"/>""", """<sz val="12"/>""");

        AssertRejected("'/xl/styles.xml' changed");
    }

    [TestMethod]
    public void RejectsASheetListThatIsNotTheKeptSheets()
    {
        Edit(WorkbookUri, """name="Keep2" """, """name="Other" """);

        AssertRejected("not the source sheet 'Keep2'");
    }

    [TestMethod]
    public void RejectsAKeptNameThatReadsARemovedSheet()
    {
        Edit(WorkbookUri, "</definedNames>", """<definedName name="Bad">Gone!$A$1</definedName></definedNames>""");

        AssertRejected("defined name 'Bad'");
    }

    [TestMethod]
    public void RejectsAThreeDimensionalSpanOverARemovedSheet()
    {
        // In the output Keep and Keep2 are neighbours, so only the source order shows the gap.
        Edit(WorkbookUri, "</definedNames>", """<definedName name="Span">SUM(Keep:Keep2!$A$1)</definedName></definedNames>""");

        AssertRejected("spans sheets of the source that the output does not have");
    }

    [TestMethod]
    public void RejectsAnIdentifierForARemovedTable()
    {
        Edit(WorkbookUri, "</definedNames>", """<definedName name="GoneRows">ROWS(GoneTable)</definedName></definedNames>""");

        AssertRejected("table 'GoneTable', which was removed");
    }

    [TestMethod]
    public void RejectsAPivotTableWhoseCacheIsNotListed()
    {
        string pivotSource = Path.Combine(testDirectory, "Pivot.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .SheetPart("Keep", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("KeptPivot", 1), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", PivotCache("Keep"), "rIdCache1")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""")
            .Save(pivotSource);
        LinkPivotTables(pivotSource);
        SheetExtractionFileResult result = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([pivotSource], Path.Combine(testDirectory, "pivot-out"), ["Keep"]))
            .GetAwaiter()
            .GetResult()
            .Files
            .Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        string pivotOutput = Path.Combine(testDirectory, "PivotOutput.xlsx");
        File.Copy(result.OutputPath!, pivotOutput);
        string workbook = ReadPart(pivotOutput, WorkbookUri);
        Assert.Contains("cacheId=\"1\"", workbook);
        ReplacePart(pivotOutput, WorkbookUri, workbook.Replace("cacheId=\"1\"", "cacheId=\"7\"", StringComparison.Ordinal));

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(pivotSource, pivotOutput, ["Keep"], CancellationToken.None));
        StringAssert.Contains(exception.Message, "uses cache 1");
    }

    [TestMethod]
    public void RejectsAChangedNameDefinition()
    {
        Edit(WorkbookUri, "Keep2!$A$1</definedName>", "Keep2!$A$2</definedName>");

        AssertRejected("defined name 'Fine', which now means something else");
    }

    [TestMethod]
    public void RejectsARemovedNameAFormulaStillUses()
    {
        Edit(WorkbookUri, """<definedName name="Fine">Keep2!$A$1</definedName>""", string.Empty);

        AssertRejected("defined name 'Fine', which was removed");
    }

    [TestMethod]
    public void RejectsASharedFormulaWhoseDefinitionWasRemoved()
    {
        Edit(WorksheetUri(0), """<c r="D1"><f t="shared" ref="D1:D2" si="0">B1*2</f><v>10</v></c>""", """<c r="D1"><v>10</v></c>""");

        AssertRejected("sharing formula 0");
    }

    [TestMethod]
    public void RejectsATableThatLostMoreThanFormulaDefinitions()
    {
        Edit(TableUri, """<tableColumn id="2" name="B" />""", string.Empty, """<tableColumn id="2" name="B"/>""");

        AssertRejected("table 'T'");
    }

    [TestMethod]
    public void RejectsAChangedConditionalFormat()
    {
        Edit(WorksheetUri(0), "Keep2!$A$1&gt;1", "Gone!$A$1&gt;1");

        AssertRejected("Keep");
    }

    [TestMethod]
    public void RejectsALinkToAnotherWorkbook()
    {
        Edit(WorkbookUri, "</sheets>", """</sheets><externalReferences><externalReference r:id="rIdNone"/></externalReferences>""");

        AssertRejected("another workbook");
    }

    [TestMethod]
    public void RejectsAnActiveTabOutsideTheKeptSheets()
    {
        Edit(WorkbookUri, "<sheets>", """<bookViews><workbookView activeTab="5"/></bookViews><sheets>""");

        AssertRejected("active sheet");
    }

    private void Verify() =>
        OpenXmlExtractVerifier.Verify(source, output, KeptSheets, CancellationToken.None);

    private void AssertRejected(string messagePart)
    {
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(Verify);
        StringAssert.Contains(exception.Message, messagePart);
    }

    private void Edit(string uri, string oldText, string newText, string? alternative = null)
    {
        string xml = ReadPart(output, uri);
        string target = xml.Contains(oldText, StringComparison.Ordinal) || alternative is null ? oldText : alternative;
        Assert.Contains(target, xml, $"Part '{uri}' does not contain '{target}':{Environment.NewLine}{xml}");
        ReplacePart(output, uri, xml.Replace(target, newText, StringComparison.Ordinal));
    }

    private void AddPart(string uri, string contentType, string xml)
    {
        using Package package = Package.Open(output, FileMode.Open, FileAccess.ReadWrite);
        PackagePart part = package.CreatePart(new Uri(uri, UriKind.Relative), contentType);
        using Stream stream = part.GetStream(FileMode.Create, FileAccess.Write);
        stream.Write(Encoding.UTF8.GetBytes(xml));
    }
}
