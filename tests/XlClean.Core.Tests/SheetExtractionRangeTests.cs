namespace XlClean.Core.Tests;

using System.Globalization;
using System.IO.Packaging;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.ExtractTestWorkbook;

/// <summary>
/// Extraction with a kept range (plans/extract-range.md): every table row of the design over
/// generated workbooks, with the sheet "Data" limited to B2:D5 unless a test says otherwise.
/// </summary>
[TestClass]
public sealed class SheetExtractionRangeTests
{
    private const string KeptRange = "B2:D5";
    private const string HyperlinkRelationship = RelationshipNamespace + "/hyperlink";
    private const string DrawingRelationship = RelationshipNamespace + "/drawing";
    private const string DrawingContentType = "application/vnd.openxmlformats-officedocument.drawing+xml";
    private const string VmlRelationship = RelationshipNamespace + "/vmlDrawing";
    private const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
    private const string CommentsRelationship = RelationshipNamespace + "/comments";
    private const string CommentsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
    private const string Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    private static readonly XNamespace MainNamespace = Main;

    private string testDirectory = null!;
    private string outputDirectory = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        outputDirectory = Path.Combine(testDirectory, "out");
        Directory.CreateDirectory(testDirectory);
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
    public async Task KeepsTheCellsOfTheRangeAndFreezesWhatReadsOutsideIt()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Data",
                """<row r="1" spans="1:6"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>""" +
                """<row r="2" spans="1:6" ht="20" customHeight="1"><c r="A2"><v>5</v></c><c r="B2"><v>10</v></c><c r="C2"><f>B2*2</f><v>20</v></c>""" +
                """<c r="D2"><f>A2+1</f><v>6</v></c><c r="F2" t="s"><v>1</v></c></row>""" +
                """<row r="3" spans="2:4"><c r="B3"><f>Other!A1</f><v>3</v></c><c r="C3"><f>SUM(B2:C2)</f><v>30</v></c></row>""" +
                """<row r="4"><c r="B4"><f>SUM(A1:B2)</f><v>18</v></c></row>""" +
                """<row r="5"><c r="B5" t="s"><v>0</v></c></row>""" +
                """<row r="8"><c r="A8"><v>1</v></c></row>""",
                """<mergeCells count="3"><mergeCell ref="B2:C2"/><mergeCell ref="E7:F8"/><mergeCell ref="A1:A2"/></mergeCells>""",
                before: """<dimension ref="A1:F8"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><cols><col min="1" max="6" width="12" customWidth="1"/></cols>""")
            .Sheet(
                "Other",
                """<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>Data!B2+Data!A1</f><v>11</v></c><c r="C1"><f>Data!C2</f><v>20</v></c>""" +
                """<c r="D1"><f>Outside*2</f><v>2</v></c><c r="E1"><f>SUM(Inside)</f><v>69</v></c></row>""")
            .Strings("kept", "outside")
            .Names("""<definedName name="Inside">Data!$B$2:$D$5</definedName><definedName name="Outside">Data!$A$1</definedName>""")
            .CalcChain()
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["data", "Other"], ("data", KeptRange));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        SheetExtractionChanges changes = result.Changes!;
        Assert.AreEqual("Data,Other", string.Join(',', changes.KeptSheets));
        Assert.AreEqual("Data=B2:D5", string.Join(',', changes.KeptRanges.Select(range => $"{range.Sheet}={range.Range}")));
        Assert.AreEqual(5, changes.RemovedCells);
        Assert.AreEqual(4, changes.FrozenFormulas);
        Assert.AreEqual(1, changes.RemovedDefinedNames);

        string output = result.OutputPath!;
        XElement data = Root(output, WorksheetUri(0));
        Assert.AreEqual("2,3,4,5", string.Join(',', data.Descendants(MainNamespace + "row").Select(row => (string?)row.Attribute("r"))));
        Assert.AreEqual("B2,C2,D2,B3,C3,B4,B5", string.Join(',', data.Descendants(MainNamespace + "c").Select(cell => (string?)cell.Attribute("r"))));
        Assert.AreEqual("B2:D5", (string?)data.Element(MainNamespace + "dimension")!.Attribute("ref"));
        Assert.AreEqual("B2*2", Cell(data, "C2").Element(MainNamespace + "f")!.Value);
        Assert.IsNull(Cell(data, "D2").Element(MainNamespace + "f"));
        Assert.AreEqual("6", Cell(data, "D2").Element(MainNamespace + "v")!.Value);
        Assert.IsNull(Cell(data, "B4").Element(MainNamespace + "f"));
        Assert.AreEqual("Other!A1", Cell(data, "B3").Element(MainNamespace + "f")!.Value);

        XElement[] rows = [.. data.Descendants(MainNamespace + "row")];
        Assert.IsNull(rows[0].Attribute("spans"), "1:6 reaches outside the kept columns.");
        Assert.AreEqual("20", (string?)rows[0].Attribute("ht"));
        Assert.AreEqual("2:4", (string?)rows[1].Attribute("spans"));
        XElement merged = data.Element(MainNamespace + "mergeCells")!;
        Assert.AreEqual("1", (string?)merged.Attribute("count"));
        Assert.AreEqual("B2:C2", (string?)merged.Elements().Single().Attribute("ref"));
        Assert.IsNotNull(data.Element(MainNamespace + "cols"));

        XElement other = Root(output, WorksheetUri(1));
        Assert.IsNull(Cell(other, "B1").Element(MainNamespace + "f"));
        Assert.AreEqual("Data!C2", Cell(other, "C1").Element(MainNamespace + "f")!.Value);
        Assert.IsNull(Cell(other, "D1").Element(MainNamespace + "f"));
        Assert.AreEqual("SUM(Inside)", Cell(other, "E1").Element(MainNamespace + "f")!.Value);

        Assert.DoesNotContain("outside", ReadPart(output, SharedStringsUri));
        Assert.IsFalse(PartExists(output, CalcChainUri));
        Assert.AreEqual("1", (string?)Root(output, WorkbookUri).Element(MainNamespace + "calcPr")!.Attribute("fullCalcOnLoad"));

        using SpreadsheetDocument document = SpreadsheetDocument.Open(output, false);
        ValidationErrorInfo[] errors = [.. new OpenXmlValidator().Validate(document)];
        Assert.IsEmpty(errors, string.Join(Environment.NewLine, errors.Select(error => error.Description)));
    }

    [TestMethod]
    public async Task ARangeThatHoldsNoCellLeavesAnEmptySheet()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", """<row r="1"><c r="A1"><v>1</v></c></row>""", before: """<dimension ref="A1"/>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", "C3:D4"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.RemovedCells);
        XElement data = Root(result.OutputPath!, WorksheetUri(0));
        Assert.IsFalse(data.Descendants(MainNamespace + "row").Any());
        Assert.AreEqual("A1", (string?)data.Element(MainNamespace + "dimension")!.Attribute("ref"));
        Assert.AreEqual("1", (string?)Root(result.OutputPath!, WorkbookUri).Element(MainNamespace + "calcPr")!.Attribute("fullCalcOnLoad"));
    }

    [TestMethod]
    public async Task ARangeCoveringEveryCellChangesNothingButTheReport()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", """<row r="2"><c r="B2"><v>1</v></c><c r="C2"><f>B2+1</f><v>2</v></c></row>""", before: """<dimension ref="B2:C2"/>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", "A:C"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(0, result.Changes!.RemovedCells);
        Assert.AreEqual(0, result.Changes.FrozenFormulas);
        Assert.AreEqual("Data=A1:C1048576", string.Join(',', result.Changes.KeptRanges.Select(range => $"{range.Sheet}={range.Range}")));
        Assert.AreEqual("B2+1", Cell(Root(result.OutputPath!, WorksheetUri(0)), "C2").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task WithoutRangesTheReportHasNone()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Data", """<row r="1"><c r="A1"><v>1</v></c></row>""").Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"]);

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsEmpty(result.Changes!.KeptRanges);
        Assert.AreEqual(0, result.Changes.RemovedCells);
    }

    [TestMethod]
    [DataRow("""<mergeCells count="1"><mergeCell ref="B2:C3"/></mergeCells>""", "kept", "mergeCell", DisplayName = "merged cell inside")]
    [DataRow("""<mergeCells count="1"><mergeCell ref="E7:F8"/></mergeCells>""", "dropped", "mergeCell", DisplayName = "merged cell outside")]
    [DataRow("""<mergeCells count="1"><mergeCell ref="C5:C6"/></mergeCells>""", "fails", "crosses the edge", DisplayName = "merged cell crossing")]
    [DataRow("""<conditionalFormatting sqref="B2:C3"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>""", "kept", "conditionalFormatting", DisplayName = "conditional format inside")]
    [DataRow("""<conditionalFormatting sqref="A1:A8 F1"><cfRule type="expression" priority="1"><formula>A1&gt;Gone!A1</formula></cfRule></conditionalFormatting>""", "dropped", "conditionalFormatting", DisplayName = "conditional format outside, its formula not read")]
    [DataRow("""<conditionalFormatting sqref="A1:B2"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>""", "fails", "crosses the edge", DisplayName = "conditional format crossing")]
    [DataRow("""<conditionalFormatting sqref="B2:B5"><cfRule type="expression" priority="1"><formula>B2&gt;A2</formula></cfRule></conditionalFormatting>""", "fails", "cell outside a kept range", DisplayName = "conditional format reading outside")]
    [DataRow("""<conditionalFormatting sqref="C2:D5"><cfRule type="expression" priority="1"><formula>C2&gt;B2</formula></cfRule></conditionalFormatting>""", "kept", "conditionalFormatting", DisplayName = "conditional format reading inside after its shift")]
    [DataRow("""<conditionalFormatting sqref="D5 C2"><cfRule type="expression" priority="1"><formula>D5&gt;0</formula></cfRule></conditionalFormatting>""", "fails", "cell outside a kept range", DisplayName = "conditional format list read from either anchor")]
    [DataRow("""<dataValidations count="1"><dataValidation type="whole" sqref="B2:B3"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations>""", "kept", "dataValidation", DisplayName = "validation inside")]
    [DataRow("""<dataValidations count="1"><dataValidation type="list" sqref="F1:F8"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>""", "dropped", "dataValidation", DisplayName = "validation outside")]
    [DataRow("""<dataValidations count="1"><dataValidation type="whole" sqref="D4:E4"><formula1>1</formula1></dataValidation></dataValidations>""", "fails", "crosses the edge", DisplayName = "validation crossing")]
    [DataRow("""<dataValidations count="1"><dataValidation type="list" sqref="B2"><formula1>$F$1:$F$3</formula1></dataValidation></dataValidations>""", "fails", "cell outside a kept range", DisplayName = "validation reading outside")]
    [DataRow("""<hyperlinks><hyperlink ref="C3" location="Other!A1" display="go"/></hyperlinks>""", "kept", "hyperlink", DisplayName = "hyperlink inside")]
    [DataRow("""<hyperlinks><hyperlink ref="F8" location="Other!A1" display="go"/></hyperlinks>""", "dropped", "hyperlink", DisplayName = "hyperlink outside")]
    [DataRow("""<hyperlinks><hyperlink ref="D5:E6" location="Other!A1" display="go"/></hyperlinks>""", "fails", "crosses the edge", DisplayName = "hyperlink crossing")]
    [DataRow("""<cellWatches><cellWatch r="B2"/></cellWatches>""", "kept", "cellWatch", DisplayName = "cell watch inside")]
    [DataRow("""<cellWatches><cellWatch r="A1"/></cellWatches>""", "dropped", "cellWatch", DisplayName = "cell watch outside")]
    [DataRow("""<autoFilter ref="B2:D5"/>""", "kept", "autoFilter", DisplayName = "auto filter inside")]
    [DataRow("""<autoFilter ref="A1:D5"/>""", "fails", "auto filter", DisplayName = "auto filter outside")]
    [DataRow("""<sortState ref="B3:D5"><sortCondition ref="B3:B5"/></sortState>""", "kept", "sortState", DisplayName = "sort state inside")]
    [DataRow("""<sortState ref="B3:D6"><sortCondition ref="B3:B6"/></sortState>""", "fails", "sort state", DisplayName = "sort state outside")]
    [DataRow("""<scenarios><scenario name="S" count="1"><inputCells r="B2" val="2"/></scenario></scenarios>""", "kept", "scenario", DisplayName = "scenario inside")]
    [DataRow("""<scenarios><scenario name="S" count="1"><inputCells r="A1" val="2"/></scenario></scenarios>""", "fails", "scenario input cell", DisplayName = "scenario outside")]
    [DataRow("""<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"/></customSheetViews>""", "fails", "customSheetViews", DisplayName = "custom view")]
    [DataRow("""<smartTags/>""", "fails", "smartTags", DisplayName = "unclassified element")]
    [DataRow("""<x14:unknown/>""", "fails", "unknown", DisplayName = "element in another namespace")]
    [DataRow("""<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><rowBreaks count="1" manualBreakCount="1"><brk id="9" max="16383" man="1"/></rowBreaks>""", "kept", "rowBreaks", DisplayName = "position-free content stays")]
    [DataRow("""<ignoredErrors><ignoredError sqref="A1:F8" numberStoredAsText="1"/></ignoredErrors>""", "kept", "ignoredError", DisplayName = "ignored errors stay")]
    [DataRow("""<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Other!A1:A3</xm:f><xm:sqref>C2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>""", "kept", "sparkline", DisplayName = "sparkline inside")]
    [DataRow("""<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Other!A1:A3</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>""", "fails", "sparkline", DisplayName = "sparkline outside")]
    [DataRow("""<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000002}"><xm:f>A1&gt;1</xm:f></x14:cfRule><xm:sqref>F8</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>""", "dropped", "extLst", DisplayName = "x14 conditional format outside")]
    [DataRow("""<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000002}"><xm:f>1</xm:f></x14:cfRule><xm:sqref>A2:B2</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>""", "fails", "crosses the edge", DisplayName = "x14 conditional format crossing")]
    [DataRow("""<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Other!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>""", "kept", "x14:dataValidation", DisplayName = "x14 validation inside")]
    [DataRow("""<extLst><ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}"><x14:slicerList/></ext></extLst>""", "fails", "slicerList", DisplayName = "unclassified extension")]
    public async Task KeepsDropsOrFailsContentByWhereItSits(string after, string outcome, string marker)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid(), after)
            .Sheet("Other", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", KeptRange));

        if (outcome == "fails")
        {
            AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, marker);
            return;
        }

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        string worksheet = ReadPart(result.OutputPath!, WorksheetUri(0));
        if (outcome == "kept")
        {
            StringAssert.Contains(worksheet, marker);
        }
        else
        {
            Assert.DoesNotContain(marker, worksheet);
        }
    }

    [TestMethod]
    public async Task FilteredListsKeepOnlyTheItemsInsideAndRecount()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Data",
                Grid(),
                """<dataValidations count="2"><dataValidation type="whole" sqref="B2"><formula1>1</formula1></dataValidation>""" +
                """<dataValidation type="whole" sqref="F8"><formula1>2</formula1></dataValidation></dataValidations>""" +
                """<hyperlinks><hyperlink ref="B2" r:id="rIdKept"/><hyperlink ref="F8" r:id="rIdGone"/><hyperlink ref="A1" r:id="rIdKept"/></hyperlinks>""")
            .Save(input);
        AddExternalRelationship(input, WorksheetUri(0), HyperlinkRelationship, "https://example.com/kept", "rIdKept");
        AddExternalRelationship(input, WorksheetUri(0), HyperlinkRelationship, "https://example.com/gone", "rIdGone");

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        XElement data = Root(result.OutputPath!, WorksheetUri(0));
        XElement validations = data.Element(MainNamespace + "dataValidations")!;
        Assert.AreEqual("1", (string?)validations.Attribute("count"));
        Assert.AreEqual("B2", (string?)validations.Elements().Single().Attribute("sqref"));
        Assert.AreEqual("B2", (string?)data.Element(MainNamespace + "hyperlinks")!.Elements().Single().Attribute("ref"));

        using Package package = Package.Open(result.OutputPath!, FileMode.Open, FileAccess.Read);
        string[] relationships = [.. package.GetPart(new Uri(WorksheetUri(0), UriKind.Relative)).GetRelationships().Select(relationship => relationship.Id)];
        Assert.AreEqual("rIdKept", string.Join(',', relationships), "A dropped hyperlink takes its relationship only when no kept one shares it.");
    }

    [TestMethod]
    [DataRow("B2:C4", true, DisplayName = "inside")]
    [DataRow("A1:C4", false, DisplayName = "crossing")]
    public async Task ATableMustBeInsideTheRange(string reference, bool succeeds)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .Table("Data", $"""<table xmlns="{Main}" id="1" name="T" displayName="T" ref="{reference}"><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, "table");
    }

    [TestMethod]
    [DataRow("<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>", true, "", DisplayName = "two-cell anchor inside")]
    [DataRow("<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor>", false, "drawing object", DisplayName = "two-cell anchor crossing")]
    [DataRow("<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"1\" cy=\"1\"/><xdr:clientData/></xdr:oneCellAnchor>", false, "oneCellAnchor", DisplayName = "one-cell anchor")]
    [DataRow("<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"1\" cy=\"1\"/><xdr:clientData/></xdr:absoluteAnchor>", false, "absoluteAnchor", DisplayName = "absolute anchor")]
    public async Task ADrawingObjectMustBeAnchoredInsideTheRange(string anchor, bool succeeds, string messagePart)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid(), """<drawing r:id="rIdDrawing"/>""")
            .SheetPart("Data", DrawingRelationship, DrawingContentType, "/xl/drawings/drawing1.xml", $"""<xdr:wsDr xmlns:xdr="{Xdr}">{anchor}</xdr:wsDr>""", "rIdDrawing")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, messagePart);
    }

    [TestMethod]
    [DataRow("C3", "<x:Row>2</x:Row><x:Column>2</x:Column>", true, DisplayName = "inside")]
    [DataRow("A1", "<x:Row>2</x:Row><x:Column>2</x:Column>", false, DisplayName = "comment outside")]
    [DataRow("C3", "<x:Row>0</x:Row><x:Column>0</x:Column>", false, DisplayName = "note shape outside")]
    public async Task ACommentMustBeInsideTheRange(string reference, string noteCell, bool succeeds)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid(), """<legacyDrawing r:id="rIdVml"/>""")
            .SheetPart(
                "Data",
                CommentsRelationship,
                CommentsContentType,
                "/xl/comments1.xml",
                $"""<comments xmlns="{Main}"><authors><author>a</author></authors><commentList><comment ref="{reference}" authorId="0"><text><t>note</t></text></comment></commentList></comments>""",
                "rIdComments")
            .SheetPart(
                "Data",
                VmlRelationship,
                VmlContentType,
                "/xl/drawings/vmlDrawing1.vml",
                $"""<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Note">{noteCell}</x:ClientData></v:shape></xml>""",
                "rIdVml")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, "comment");
    }

    [TestMethod]
    [DataRow("1, 0, 1, 0, 2, 0, 3, 0", true, "", DisplayName = "control inside")]
    [DataRow("0, 0, 0, 0, 2, 0, 3, 0", false, "control at A1:C4", DisplayName = "control outside")]
    [DataRow("", false, "without a readable anchor", DisplayName = "control without an anchor")]
    public async Task AControlShapeMustBeAnchoredInsideTheRange(string anchor, bool succeeds, string messagePart)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        string anchorXml = anchor.Length == 0 ? string.Empty : $"<x:Anchor>{anchor}</x:Anchor>";
        new ExtractTestWorkbook()
            .Sheet("Data", Grid(), """<legacyDrawing r:id="rIdVml"/>""")
            .SheetPart(
                "Data",
                VmlRelationship,
                VmlContentType,
                "/xl/drawings/vmlDrawing1.vml",
                $"""<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Button">{anchorXml}</x:ClientData></v:shape></xml>""",
                "rIdVml")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, messagePart);
    }

    [TestMethod]
    [DataRow("C3", true, DisplayName = "inside")]
    [DataRow("E3", false, DisplayName = "outside")]
    public async Task AThreadedCommentMustBeInsideTheRange(string reference, bool succeeds)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .SheetPart(
                "Data",
                "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
                "application/vnd.ms-excel.threadedcomments+xml",
                "/xl/threadedComments/threadedComment1.xml",
                $$"""<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="{{reference}}" dT="2026-12-14T00:00:00.00" personId="{00000000-0000-0000-0000-000000000001}" id="{00000000-0000-0000-0000-000000000002}"><text>note</text></threadedComment></ThreadedComments>""",
                "rIdThreaded")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, $"threaded comment at {reference}:{reference}");
    }

    [TestMethod]
    [DataRow("controls", 1, 1, 3, 4, true, DisplayName = "control inside")]
    [DataRow("controls", 1, 1, 5, 4, false, DisplayName = "control crossing")]
    [DataRow("oleObjects", 1, 1, 3, 4, true, DisplayName = "OLE object inside")]
    [DataRow("oleObjects", 6, 6, 7, 7, false, DisplayName = "OLE object outside")]
    [DataRow("alternate", 1, 1, 3, 4, true, DisplayName = "wrapped control inside")]
    [DataRow("alternate", 0, 0, 2, 2, false, DisplayName = "wrapped control crossing")]
    public async Task AControlOrOleObjectAnchorMustBeInsideTheRange(string wrapper, int firstColumn, int firstRow, int lastColumn, int lastRow, bool succeeds)
    {
        string anchor = $"<anchor moveWithCells=\"1\"><from><xdr:col>{firstColumn}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{firstRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></from>" +
            $"<to><xdr:col>{lastColumn}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{lastRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>";
        string control = $"""<controls><control shapeId="1025" name="Box"><controlPr defaultSize="0">{anchor}</controlPr></control></controls>""";
        string content = wrapper switch
        {
            "controls" => control,
            "oleObjects" => $"""<oleObjects><oleObject progId="Package" shapeId="1026"><objectPr defaultSize="0">{anchor}</objectPr></oleObject></oleObjects>""",
            _ => $"""<mc:AlternateContent xmlns:mc="{Mc}"><mc:Choice Requires="x14">{control}</mc:Choice></mc:AlternateContent>""",
        };
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid(), content.Replace("<anchor ", $"<anchor xmlns:xdr=\"{Xdr}\" ", StringComparison.Ordinal))
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, "control or OLE object");
    }

    [TestMethod]
    [DataRow("_x0000_s1025", true, "", DisplayName = "its own shape inside")]
    [DataRow("_x0000_s1026", false, "control or OLE object (shape 1025) with neither", DisplayName = "only another shape inside")]
    [DataRow("", false, "control or OLE object (shape 1025) with neither", DisplayName = "no legacy drawing")]
    public async Task AControlWithoutAnAnchorMustHaveItsOwnShapeInside(string shape, bool succeeds, string messagePart)
    {
        // Excel 2007 controls have no anchor; their legacy drawing shape, _x0000_s1025 for
        // shapeId 1025, places them.
        string input = Path.Combine(testDirectory, "Book.xlsx");
        ExtractTestWorkbook workbook = new ExtractTestWorkbook()
            .Sheet("Data", Grid(), (shape.Length > 0 ? """<legacyDrawing r:id="rIdVml"/>""" : string.Empty) + """<controls><control shapeId="1025" name="Box"/></controls>""");
        if (shape.Length > 0)
        {
            workbook.SheetPart(
                "Data",
                VmlRelationship,
                VmlContentType,
                "/xl/drawings/vmlDrawing1.vml",
                $"""<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="{shape}" o:spid="{shape}" type="#_x0000_t201"><x:ClientData ObjectType="Checkbox"><x:Anchor>1, 0, 1, 0, 3, 0, 4, 0</x:Anchor></x:ClientData></v:shape></xml>""",
                "rIdVml");
        }

        workbook.Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, messagePart);
    }

    [TestMethod]
    public async Task AControlAnchoredInOneFormNeedsNoShape()
    {
        string anchor = $"<anchor xmlns:xdr=\"{Xdr}\" moveWithCells=\"1\"><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></from>" +
            "<to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>";
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Data",
                Grid(),
                $"""<controls><mc:AlternateContent xmlns:mc="{Mc}"><mc:Choice Requires="x14"><control shapeId="1025" name="Box"><controlPr defaultSize="0">{anchor}</controlPr></control></mc:Choice><mc:Fallback><control shapeId="1025" name="Box"/></mc:Fallback></mc:AlternateContent></controls>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, true, string.Empty);
    }

    [TestMethod]
    [DataRow("legacyDrawingHF", "CH", "", true, "", DisplayName = "header picture")]
    [DataRow("legacyDrawingHF", "RFEVEN", "", true, "", DisplayName = "even-page footer picture")]
    [DataRow("legacyDrawingHF", "Picture1", "", false, "not placed on its cells", DisplayName = "unnamed shape in the header drawing")]
    [DataRow("legacyDrawingHF", "CH", "<x:ClientData ObjectType=\"Button\"><x:Anchor>0, 0, 0, 0, 2, 0, 3, 0</x:Anchor></x:ClientData>", false, "control at A1:C4", DisplayName = "control outside in the header drawing")]
    [DataRow("legacyDrawing", "CH", "", false, "not placed on its cells", DisplayName = "header-named shape in the cell drawing")]
    [DataRow("legacyDrawing r:id=\"rIdVml\"/><legacyDrawingHF", "CH", "", false, "not placed on its cells", DisplayName = "one drawing named as both")]
    public async Task OnlyTheHeaderAndFooterDrawingMayHoldUnplacedPictures(string element, string shapeId, string clientData, bool succeeds, string messagePart)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid(), $"""<{element} r:id="rIdVml"/>""")
            .SheetPart(
                "Data",
                VmlRelationship,
                VmlContentType,
                "/xl/drawings/vmlDrawing1.vml",
                $"""<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="{shapeId}" o:spid="_x0000_s1025" type="#_x0000_t75" style="position:absolute;width:40pt;height:30pt">{clientData}</v:shape></xml>""",
                "rIdVml")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertOutcome(result, succeeds, messagePart);
    }

    [TestMethod]
    [DataRow("A1:D5", true, DisplayName = "pivot table and source inside")]
    [DataRow("B2:D5", false, DisplayName = "pivot table and source outside")]
    public async Task APivotTableAndItsSourceMustBeInsideTheRange(string range, bool succeeds)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .SheetPart("Data", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("Pivot", 1), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", PivotCache("Data"), "rIdCache1")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", range));

        AssertOutcome(result, succeeds, "pivot table");
    }

    [TestMethod]
    [DataRow("", true, DisplayName = "current layout")]
    [DataRow(" gridDropZones=\"1\"", false, DisplayName = "classic layout")]
    public async Task AClassicPivotTableKeepsItsPageRowInsideTheRange(string layout, bool succeeds)
    {
        // A body at C4:D5 without page fields; the classic layout's page row is C2:D2.
        string input = Path.Combine(testDirectory, "Book.xlsx");
        string pivot = PivotTable("Pivot", 1)
            .Replace("<location ref=\"C1:D3\"", "<location ref=\"C4:D5\"", StringComparison.Ordinal)
            .Replace(" dataCaption=", layout + " dataCaption=", StringComparison.Ordinal);
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .SheetPart("Data", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", pivot, "rIdPivot")
            .WorkbookPart(
                PivotCacheRelationship,
                PivotCacheContentType,
                "/xl/pivotCache/pivotCacheDefinition1.xml",
                PivotCache("Data").Replace("ref=\"A1:A2\"", "ref=\"A3:A4\"", StringComparison.Ordinal),
                "rIdCache1")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", "A3:D5"));

        AssertOutcome(result, succeeds, "pivot table at C2:D5");
    }

    [TestMethod]
    public async Task ARelationshipThisToolCannotPlaceFails()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .SheetPart(
                "Data",
                RelationshipNamespace + "/queryTable",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml",
                "/xl/queryTables/queryTable1.xml",
                $"""<queryTable xmlns="{Main}" name="Q" connectionId="1"/>""",
                "rIdQuery")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, "queryTable");
    }

    [TestMethod]
    [DataRow("""<row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">C2*2</f><v>2</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row><row r="4"><c r="B4"><f t="shared" si="0"/><v>2</v></c></row>""", "B3", false, DisplayName = "group and hull inside")]
    [DataRow("""<row r="2"><c r="B2"><f t="shared" ref="B2:B6" si="0">C2*2</f><v>2</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row><row r="6"><c r="B6"><f t="shared" si="0"/><v>2</v></c></row>""", "B3", true, DisplayName = "group crossing the edge")]
    [DataRow("""<row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">C1*2</f><v>2</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row>""", "B3", true, DisplayName = "hull reading outside")]
    [DataRow("""<row r="2"><c r="B2"><f t="shared" ref="B2:B4" si="0">$C$1*2</f><v>2</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row>""", "B2", true, DisplayName = "fixed reference outside")]
    [DataRow("""<row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">C1*2</f><v>2</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"/><v>2</v></c></row>""", "B3", true, DisplayName = "definition outside")]
    [DataRow("""<row r="2"><c r="B2"><f t="array" ref="B2:C3">C4:D5*2</f><v>2</v></c></row>""", "B2", false, DisplayName = "array inside")]
    [DataRow("""<row r="3"><c r="B3"><f t="array" ref="B3:B6">C2:C5*2</f><v>2</v></c></row>""", "B3", true, DisplayName = "array crossing the edge")]
    [DataRow("""<row r="2"><c r="B2"><v>1</v></c><c r="C2"><f>B2*2</f><v>2</v></c><c r="D2"><f>B2*3</f><v>3</v></c></row><row r="3"><c r="B3"><v>1</v></c><c r="C3"><f t="dataTable" ref="C3:D4" dt2D="0" dtr="0" r1="B2"/><v>2</v></c></row>""", "C3", false, DisplayName = "data table inside")]
    [DataRow("""<row r="3"><c r="C3"><f t="dataTable" ref="C3:D4" dt2D="0" dtr="0" r1="A1"/><v>2</v></c></row>""", "C3", true, DisplayName = "data table input outside")]
    [DataRow("""<row r="3"><c r="C3"><f t="dataTable" ref="C3:D6" dt2D="0" dtr="0" r1="B2"/><v>2</v></c></row>""", "C3", true, DisplayName = "data table crossing the edge")]
    [DataRow("""<row r="2"><c r="B2"><f t="dataTable" ref="B2:C4" dt2D="0" dtr="0" r1="C2"/><v>2</v></c></row>""", "B2", true, DisplayName = "data table whose header row is outside")]
    public async Task FormulasCoveringSeveralCellsFreezeWhenTheyReachOutside(string rows, string cell, bool frozen)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Data", rows).Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(frozen, Cell(Root(result.OutputPath!, WorksheetUri(0)), cell).Element(MainNamespace + "f") is null, rows);
    }

    [TestMethod]
    [DataRow(true, DisplayName = "on the limited sheet")]
    [DataRow(false, DisplayName = "on a sheet without a range, reading the limited one")]
    public async Task ACellSharingAFormulaFromOutsideItsMastersRangeFreezesTheGroup(bool onLimitedSheet)
    {
        // A hand-made file: the master's ref is A1:A2, but B5 shares it too and so reads D5 (or
        // Data!D5), outside the kept range A1:C10 although the group's hull lies inside.
        string prefix = onLimitedSheet ? string.Empty : "Data!";
        string shared =
            $"""<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">{prefix}C1</f><v>1</v></c><c r="C1"><v>1</v></c></row>""" +
            """<row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c><c r="C2"><v>2</v></c></row>""" +
            """<row r="5"><c r="B5"><f t="shared" si="0"/><v>42</v></c><c r="D5"><v>42</v></c></row>""";
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", onLimitedSheet ? shared : """<row r="1"><c r="C1"><v>1</v></c></row><row r="5"><c r="D5"><v>42</v></c></row>""")
            .Sheet("Other", onLimitedSheet ? """<row r="1"><c r="A1"><v>1</v></c></row>""" : shared)
            .Save(input);
        string whole = Path.Combine(testDirectory, "Whole.xlsx");
        File.Copy(input, whole);

        SheetExtractionFileResult limited = await Extract(input, ["Data", "Other"], ("Data", "A1:C10"));
        SheetExtractionFileResult unlimited = await Extract(whole, ["Data", "Other"]);

        Assert.AreEqual(WorkbookFailureKind.None, limited.FailureKind, limited.ErrorMessage);
        XElement sheet = Root(limited.OutputPath!, WorksheetUri(onLimitedSheet ? 0 : 1));
        Assert.IsFalse(sheet.Descendants(MainNamespace + "f").Any(), "Every cell of the group is frozen.");
        Assert.AreEqual("42", Cell(sheet, "B5").Element(MainNamespace + "v")!.Value);

        Assert.AreEqual(WorkbookFailureKind.None, unlimited.FailureKind, unlimited.ErrorMessage);
        Assert.AreEqual(0, unlimited.Changes!.FrozenFormulas, "Without a range nothing changes.");
    }

    [TestMethod]
    public async Task AFrozenArrayAnchorFreezesSpillReferences()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", """<row r="5"><c r="B5"><f t="array" ref="B5:B6">C1:C2</f><v>1</v></c><c r="C5"><f>SUM(_xlfn.ANCHORARRAY(Other!A1))</f><v>1</v></c></row>""")
            .Sheet("Other", """<row r="1"><c r="A1"><f t="array" ref="A1:A2">{1;2}</f><v>1</v></c><c r="B1"><f>SUM(_xlfn.ANCHORARRAY(A1))</f><v>3</v></c></row>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", KeptRange));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsNull(Cell(Root(result.OutputPath!, WorksheetUri(0)), "B5").Element(MainNamespace + "f"));
        Assert.IsNull(Cell(Root(result.OutputPath!, WorksheetUri(1)), "B1").Element(MainNamespace + "f"));
    }

    [TestMethod]
    public async Task NamesThatReadOutsideOrRelativelyAreRemovedAndTheirUsersFrozen()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .Sheet("Other", """<row r="1"><c r="A1"><f>Fixed+Relative+Bare+Free</f><v>1</v></c><c r="B1"><f>Fixed</f><v>1</v></c></row>""")
            .Names(
                """<definedName name="Fixed">Data!$B$2</definedName><definedName name="Relative">Data!B2</definedName>""" +
                """<definedName name="Bare">!$B$2</definedName><definedName name="Free">Other!B2</definedName>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", KeptRange));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(2, result.Changes!.RemovedDefinedNames);
        XElement other = Root(result.OutputPath!, WorksheetUri(1));
        Assert.IsNull(Cell(other, "A1").Element(MainNamespace + "f"));
        Assert.AreEqual("Fixed", Cell(other, "B1").Element(MainNamespace + "f")!.Value);
        Assert.AreEqual(
            "Fixed,Free",
            string.Join(',', Root(result.OutputPath!, WorkbookUri).Descendants(MainNamespace + "definedName").Select(name => (string?)name.Attribute("name"))));
    }

    [TestMethod]
    [DataRow("SUMIF($B$2:$B$4,\"&gt;0\",$C$2)", DisplayName = "SUMIF, as reproduced in Excel")]
    [DataRow("AVERAGEIF($B$2:$B$4,\"&gt;0\",$C$2)")]
    [DataRow("LOOKUP(2,$B$2:$B$4,$C$2)")]
    [DataRow("CELL(&quot;row&quot;)")]
    [DataRow("ABSREF(&quot;R[1]C[1]&quot;,$B$2)")]
    [DataRow("ACTIVE.CELL()")]
    [DataRow("SELECTION()")]
    [DataRow("OFFSET($B$2,1,1)")]
    public async Task AFunctionReachingPastItsArgumentsFreezesOnEveryKeptSheetWhileOneIsLimited(string call)
    {
        // Every reference written in the formula is inside B2:D5, and Other is not limited; the
        // function alone may read a deleted cell of Data.
        string Qualified(string text) => text.Replace("$B$", "Data!$B$", StringComparison.Ordinal).Replace("$C$", "Data!$C$", StringComparison.Ordinal);
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .Sheet("Other", $"""<row r="1"><c r="A1"><f>{Qualified(call)}</f><v>1</v></c><c r="B1"><f>Reach</f><v>1</v></c><c r="C1"><f>Data!$B$2</f><v>2</v></c></row>""")
            .Names($"""<definedName name="Reach">{Qualified(call)}</definedName>""")
            .Save(input);
        string whole = Path.Combine(testDirectory, "Whole.xlsx");
        File.Copy(input, whole);

        SheetExtractionFileResult limited = await Extract(input, ["Data", "Other"], ("Data", KeptRange));
        SheetExtractionFileResult unlimited = await Extract(whole, ["Data", "Other"]);

        Assert.AreEqual(WorkbookFailureKind.None, limited.FailureKind, limited.ErrorMessage);
        XElement other = Root(limited.OutputPath!, WorksheetUri(1));
        Assert.IsNull(Cell(other, "A1").Element(MainNamespace + "f"));
        Assert.IsNull(Cell(other, "B1").Element(MainNamespace + "f"));
        Assert.IsNotNull(Cell(other, "C1").Element(MainNamespace + "f"));
        Assert.AreEqual(1, limited.Changes!.RemovedDefinedNames);

        Assert.AreEqual(WorkbookFailureKind.None, unlimited.FailureKind, unlimited.ErrorMessage);
        Assert.AreEqual(0, unlimited.Changes!.FrozenFormulas, "Without a range nothing changes.");
        Assert.AreEqual(0, unlimited.Changes.RemovedDefinedNames);
    }

    [TestMethod]
    public async Task APivotCacheReadingOutsideALimitedSheetFails()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .Sheet("Other", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .SheetPart("Other", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("Pivot", 1), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", PivotCache("Data"), "rIdCache1")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", KeptRange));

        AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, "cell outside a kept range");
    }

    [TestMethod]
    [DataRow("Data!$B$2:$C$3", true, DisplayName = "name inside")]
    [DataRow("Data!$A$1:$C$3", false, DisplayName = "name reaching outside")]
    public async Task APivotCacheReadingANamedSourceFollowsTheName(string sales, bool succeeds)
    {
        // A worksheetSource may give a name in place of ref, with the sheet beside it.
        string input = Path.Combine(testDirectory, "Book.xlsx");
        string cache = PivotCache("Data").Replace("ref=\"A1:A2\" sheet=\"Data\"", "sheet=\"Data\" name=\"Sales\"", StringComparison.Ordinal);
        Assert.Contains("name=\"Sales\"", cache);
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .Sheet("Other", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .SheetPart("Other", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("Pivot", 1), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", cache, "rIdCache1")
            .Names($"""<definedName name="Sales">{sales}</definedName>""")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", KeptRange));

        if (succeeds)
        {
            Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        }
        else
        {
            AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, "cell outside a kept range");
        }
    }

    [TestMethod]
    [DataRow("""<row><c r="B2"><v>1</v></c></row>""", DisplayName = "row without a number")]
    [DataRow("""<row r="2"><c><v>1</v></c></row>""", DisplayName = "cell without a reference")]
    public async Task ALimitedSheetMustPlaceEveryRowAndCell(string rows)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Data", rows).Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, "cannot be limited to a range");
    }

    [TestMethod]
    [DataRow("""<row r="2"><c r="B2"><v>1</v></c></row><extLst/>""", "extLst", DisplayName = "sheetData content that is not a row")]
    [DataRow("""<row r="9"><c r="B9"><v>1</v></c><extLst/></row>""", "extLst", DisplayName = "row content that is not a cell, outside the range")]
    public async Task ALimitedSheetHoldsOnlyRowsOfCellsInItsSheetData(string rows, string element)
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Data", rows).Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", KeptRange));

        AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, $"has '{element}' among its rows and cells");
    }

    [TestMethod]
    public async Task ASheetWithoutARangeKeepsContentALimitedSheetCannotHave()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Data", Grid())
            .Sheet("Other", Grid(), """<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"/></customSheetViews><smartTags/>""")
            .Save(input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", KeptRange));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        StringAssert.Contains(ReadPart(result.OutputPath!, WorksheetUri(1)), "customSheetView");
        Assert.HasCount(48, Root(result.OutputPath!, WorksheetUri(1)).Descendants(MainNamespace + "c"));
    }

    [TestMethod]
    public async Task RangesAreSupportedForBinaryWorkbooks()
    {
        // The .xlsb rules and their parity with these are in XlsbSheetExtractionRangeTests.
        string input = Path.Combine(testDirectory, "Main.xlsb");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExtractMain.xlsb"), input);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Summary", "Calc", "Middle", "Last"], ("Summary", "A1:H20"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual("Summary=A1:H20", string.Join(',', result.Changes!.KeptRanges.Select(range => $"{range.Sheet}={range.Range}")));
        Assert.AreEqual(49, result.Changes.RemovedCells);
    }

    [TestMethod]
    public void TheRequestRejectsARangeForASheetItDoesNotKeep()
    {
        static SheetExtractionRequest Request(Dictionary<string, CellArea> ranges) => new(["Book.xlsx"], "out", ["Data"]) { KeptRanges = ranges };

        Assert.ThrowsExactly<ArgumentException>(() => Request(new() { ["Other"] = CellArea.Parse("A1") }));
        Assert.ThrowsExactly<ArgumentException>(() => Request(new(StringComparer.Ordinal) { ["Data"] = CellArea.Parse("A1"), ["DATA"] = CellArea.Parse("B2") }));
        Assert.AreEqual(CellArea.Parse("A1"), Request(new() { ["data"] = CellArea.Parse("A1") }).KeptRanges["data"]);
    }

    // Rows 1 to 8, columns A to F, each cell holding its row number.
    private static string Grid() =>
        string.Concat(Enumerable.Range(1, 8).Select(row =>
            $"""<row r="{row}">{string.Concat("ABCDEF".Select(column => $"""<c r="{column}{row}"><v>{row}</v></c>"""))}</row>"""));

    private static void AddExternalRelationship(string path, string partUri, string type, string target, string id)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite);
        package.GetPart(new Uri(partUri, UriKind.Relative)).CreateRelationship(new Uri(target, UriKind.Absolute), TargetMode.External, type, id);
    }

    private static XElement Root(string path, string uri) => XDocument.Parse(ReadPart(path, uri)).Root!;

    private static XElement Cell(XElement worksheet, string reference) =>
        worksheet.Descendants(MainNamespace + "c").Single(cell => (string?)cell.Attribute("r") == reference);

    private void AssertOutcome(SheetExtractionFileResult result, bool succeeds, string messagePart)
    {
        if (succeeds)
        {
            Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        }
        else
        {
            AssertFailedWithoutOutput(result, WorkbookFailureKind.UnsupportedWorkbookContent, messagePart);
        }
    }

    private void AssertFailedWithoutOutput(SheetExtractionFileResult result, WorkbookFailureKind kind, string messagePart)
    {
        Assert.AreEqual(kind, result.FailureKind, result.ErrorMessage);
        StringAssert.Contains(result.ErrorMessage, messagePart);
        Assert.IsNull(result.OutputPath);
        Assert.IsFalse(Directory.Exists(outputDirectory) && Directory.EnumerateFileSystemEntries(outputDirectory).Any());
    }

    private async Task<SheetExtractionFileResult> Extract(string input, string[] sheets, params (string Sheet, string Area)[] ranges)
    {
        SheetExtractionBatchResult batch = await SheetExtractionEngine.ExtractAsync(
            new SheetExtractionRequest([input], outputDirectory, sheets)
            {
                KeptRanges = ranges.ToDictionary(range => range.Sheet, range => CellArea.Parse(range.Area), StringComparer.OrdinalIgnoreCase),
            });
        return batch.Files.Single();
    }
}
