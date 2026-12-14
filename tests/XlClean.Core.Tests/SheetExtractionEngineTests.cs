namespace XlClean.Core.Tests;

using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.ExtractTestWorkbook;
using Package = System.IO.Packaging.Package;

[TestClass]
public sealed class SheetExtractionEngineTests
{
    private const string DrawingRelationship = RelationshipNamespace + "/drawing";
    private const string ChartRelationship = RelationshipNamespace + "/chart";
    private const string DrawingContentType = "application/vnd.openxmlformats-officedocument.drawing+xml";
    private const string VmlRelationship = RelationshipNamespace + "/vmlDrawing";
    private const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
    private const string ChartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    private const string Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private const string Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string A14 = "http://schemas.microsoft.com/office/drawing/2010/main";
    private const string ThumbnailRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";

    private static readonly XNamespace MainNamespace = Main;

    private string testDirectory = null!;
    private string outputDirectory = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(
            Path.GetTempPath(),
            "XlClean.Tests",
            Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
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
    public async Task KeepsNamedSheetsAndFreezesWhatTheyReadFromTheRest()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Summary", """<row r="1"><c r="A1"><f>Data!A1*2</f><v>20</v></c><c r="B1"><f>Notes!A1+1</f><v>2</v></c><c r="C1" t="s"><v>0</v></c></row>""")
            .Sheet("Data", """<row r="1"><c r="A1"><v>10</v></c><c r="B1" t="s"><v>1</v></c></row>""")
            .Sheet("Notes", """<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="s"><v>2</v></c></row>""")
            .Strings("kept text", "removed secret", "kept note")
            .AppProperties()
            .CalcChain()
            .Save(input);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        SheetExtractionFileResult result = await ExtractSingle(input, "summary", "NOTES");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(Path.Combine(outputDirectory, "Book_시트추출.xlsx"), result.OutputPath);
        SheetExtractionChanges changes = result.Changes!;
        Assert.AreEqual("Summary,Notes", string.Join(',', changes.KeptSheets));
        Assert.AreEqual("Data", string.Join(',', changes.RemovedSheets));
        Assert.AreEqual(1, changes.FrozenFormulas);
        Assert.IsFalse(changes.RemovedVbaProject);
        Assert.IsEmpty(result.Warnings);
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));

        string output = result.OutputPath!;
        XElement summary = Root(output, WorksheetUri(0));
        Assert.IsNull(Cell(summary, "A1").Element(MainNamespace + "f"));
        Assert.AreEqual("20", Cell(summary, "A1").Element(MainNamespace + "v")!.Value);
        Assert.AreEqual("Notes!A1+1", Cell(summary, "B1").Element(MainNamespace + "f")!.Value);
        Assert.AreEqual("0", Cell(summary, "C1").Element(MainNamespace + "v")!.Value);
        Assert.AreEqual("1", Cell(Root(output, WorksheetUri(2)), "B1").Element(MainNamespace + "v")!.Value);
        Assert.IsFalse(PartExists(output, WorksheetUri(1)));
        Assert.IsFalse(PartExists(output, CalcChainUri));

        Assert.DoesNotContain("removed secret", AllText(output));
        Assert.DoesNotContain("Data", ReadPart(output, AppUri));
        StringAssert.Contains(ReadPart(output, SharedStringsUri), """count="2" uniqueCount="2">""");

        XElement workbook = Root(output, WorkbookUri);
        XElement calculation = workbook.Element(MainNamespace + "calcPr")!;
        Assert.AreEqual("1", (string?)calculation.Attribute("fullCalcOnLoad"));
        Assert.AreEqual(
            "Summary,Notes",
            string.Join(',', workbook.Descendants(MainNamespace + "sheet").Select(sheet => (string?)sheet.Attribute("name"))));
    }

    [TestMethod]
    public async Task OutputOfAnSdkWorkbookPassesSchemaValidation()
    {
        string input = Path.Combine(testDirectory, "Sdk.xlsx");
        using (SpreadsheetDocument document = SpreadsheetDocument.Create(input, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            DocumentFormat.OpenXml.Spreadsheet.Sheets sheets = new();
            workbookPart.Workbook = new DocumentFormat.OpenXml.Spreadsheet.Workbook(sheets);
            foreach ((string name, string formula, string value) in new[] { ("Keep", "Drop!A1", "5"), ("Drop", "1+1", "2"), ("Also", "Keep!A1", "5") })
            {
                WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                worksheetPart.Worksheet = new DocumentFormat.OpenXml.Spreadsheet.Worksheet(new DocumentFormat.OpenXml.Spreadsheet.SheetData(
                    new DocumentFormat.OpenXml.Spreadsheet.Row(new DocumentFormat.OpenXml.Spreadsheet.Cell
                    {
                        CellReference = "A1",
                        CellFormula = new DocumentFormat.OpenXml.Spreadsheet.CellFormula(formula),
                        CellValue = new DocumentFormat.OpenXml.Spreadsheet.CellValue(value),
                    })
                    { RowIndex = 1U }));
                sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet
                {
                    Id = workbookPart.GetIdOfPart(worksheetPart),
                    SheetId = (uint)sheets.ChildElements.Count + 1,
                    Name = name,
                });
            }

            workbookPart.Workbook.Append(new DocumentFormat.OpenXml.Spreadsheet.DefinedNames(
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("Drop!$A$1") { Name = "Gone" },
                new DocumentFormat.OpenXml.Spreadsheet.DefinedName("Also!$A$1") { Name = "Local", LocalSheetId = 2U }));
        }

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep", "Also");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        using SpreadsheetDocument output = SpreadsheetDocument.Open(result.OutputPath!, false);
        ValidationErrorInfo[] errors = [.. new OpenXmlValidator().Validate(output)];
        Assert.IsEmpty(errors, string.Join(Environment.NewLine, errors.Select(error => error.Description)));
        Assert.AreEqual(1, result.Changes!.RemovedDefinedNames);
        DocumentFormat.OpenXml.Spreadsheet.DefinedName local = output.WorkbookPart!.Workbook!.DefinedNames!
            .Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>().Single();
        Assert.AreEqual(1U, local.LocalSheetId?.Value);
    }

    [TestMethod]
    public async Task TaintedSharedFormulaFreezesTheWholeGroupAndKeepsOthers()
    {
        string input = Path.Combine(testDirectory, "Shared.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f t="shared" ref="A1:A3" si="0">Gone!A1</f><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="1">A1*2</f><v>2</v></c></row>""" +
                """<row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c><c r="B2"><f t="shared" si="1"/><v>4</v></c></row>""" +
                """<row r="3"><c r="A3"><f t="shared" si="0"/><v>3</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(3, result.Changes!.FrozenFormulas);
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        foreach (string reference in new[] { "A1", "A2", "A3" })
        {
            Assert.IsNull(Cell(sheet, reference).Element(MainNamespace + "f"), reference);
        }

        Assert.AreEqual("A1*2", Cell(sheet, "B1").Element(MainNamespace + "f")!.Value);
        Assert.IsNotNull(Cell(sheet, "B2").Element(MainNamespace + "f"));
    }

    [TestMethod]
    public async Task SharedCellWithoutDefinitionIsFrozen()
    {
        string input = Path.Combine(testDirectory, "Orphan.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="2"><c r="A2"><f t="shared" si="7"/><v>2</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.FrozenFormulas);
    }

    [TestMethod]
    public async Task TaintedArrayFormulaLosesItsDefinition()
    {
        string input = Path.Combine(testDirectory, "Array.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f t="array" ref="A1:A2">Gone!A1:A2</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>""" +
                """<row r="3"><c r="A3"><f t="array" ref="A3">SUM(A1:A2)</f><v>3</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        Assert.IsNull(Cell(sheet, "A1").Element(MainNamespace + "f"));
        Assert.AreEqual("2", Cell(sheet, "A2").Element(MainNamespace + "v")!.Value);
        Assert.AreEqual("SUM(A1:A2)", Cell(sheet, "A3").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task TableFormulaDefinitionThatReadsARemovedSheetIsRemoved()
    {
        string input = Path.Combine(testDirectory, "Table.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c><c r="B1" t="inlineStr"><is><t>B</t></is></c><c r="C1" t="inlineStr"><is><t>C</t></is></c></row>""" +
                """<row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>Gone!A1</f><v>5</v></c><c r="C2"><f>Sales[[#This Row],[A]]*2</f><v>2</v></c></row>""" +
                """<row r="3"><c r="A3"><v>1</v></c><c r="B3"><v>5</v></c><c r="C3"><v>2</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>5</v></c></row>""")
            .Table(
                "Keep",
                $"""<table xmlns="{Main}" id="1" name="Sales" displayName="Sales" ref="A1:C3" totalsRowCount="1"><tableColumns count="3"><tableColumn id="1" name="A" totalsRowFunction="sum"/><tableColumn id="2" name="B" totalsRowFunction="custom"><calculatedColumnFormula>Gone!A1</calculatedColumnFormula><totalsRowFormula>SUM(Gone!A1)</totalsRowFormula></tableColumn><tableColumn id="3" name="C"><calculatedColumnFormula>Sales[[#This Row],[A]]*2</calculatedColumnFormula></tableColumn></tableColumns></table>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.FrozenFormulas);
        Assert.AreEqual(2, result.Changes.RemovedTableFormulaDefinitions);
        string table = ReadPart(result.OutputPath!, "/xl/tables/table1_1.xml");
        Assert.DoesNotContain("Gone", table);
        StringAssert.Contains(table, """totalsRowFunction="custom""");
        StringAssert.Contains(table, "<calculatedColumnFormula>Sales[[#This Row],[A]]*2</calculatedColumnFormula>");
        Assert.AreEqual("Sales[[#This Row],[A]]*2", Cell(Root(result.OutputPath!, WorksheetUri(0)), "C2").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task TaintedDefinedNamesAreDeletedAndLocalNamesRenumbered()
    {
        string input = Path.Combine(testDirectory, "Names.xlsx");
        new ExtractTestWorkbook()
            .Sheet("First", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Keep", """<row r="1"><c r="A1"><f>Rate*2</f><v>4</v></c><c r="B1"><f>Total+1</f><v>2</v></c><c r="C1"><f>LocalRate</f><v>9</v></c><c r="D1"><f>Fine</f><v>1</v></c></row>""")
            .Names(
                """<definedName name="Rate">First!$A$1</definedName>""" +
                """<definedName name="Total">Rate+1</definedName>""" +
                """<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">First!$A$1</definedName>""" +
                """<definedName name="LocalRate" localSheetId="1">Keep!$A$1</definedName>""" +
                """<definedName name="Fine">Keep!$A$1</definedName>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(3, result.Changes!.RemovedDefinedNames);
        Assert.AreEqual(2, result.Changes.FrozenFormulas);
        XElement[] names = [.. Root(result.OutputPath!, WorkbookUri).Descendants(MainNamespace + "definedName")];
        Assert.AreEqual("LocalRate,Fine", string.Join(',', names.Select(name => (string?)name.Attribute("name"))));
        Assert.AreEqual("0", (string?)names[0].Attribute("localSheetId"));
        XElement sheet = Root(result.OutputPath!, WorksheetUri(1));
        Assert.IsNull(Cell(sheet, "A1").Element(MainNamespace + "f"));
        Assert.IsNull(Cell(sheet, "B1").Element(MainNamespace + "f"));
        Assert.AreEqual("LocalRate", Cell(sheet, "C1").Element(MainNamespace + "f")!.Value);
        Assert.AreEqual("Fine", Cell(sheet, "D1").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task ThreeDimensionalRangeIsFrozenOnlyWhenItSpansARemovedSheet()
    {
        string input = Path.Combine(testDirectory, "Span.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Sum", """<row r="1"><c r="A1"><f>SUM(Jan:Mar!A1)</f><v>6</v></c><c r="B1"><f>SUM(Mar:Apr!A1)</f><v>7</v></c></row>""")
            .Sheet("Jan", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Feb", """<row r="1"><c r="A1"><v>2</v></c></row>""")
            .Sheet("Mar", """<row r="1"><c r="A1"><v>3</v></c></row>""")
            .Sheet("Apr", """<row r="1"><c r="A1"><v>4</v></c></row>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Sum", "Jan", "Mar", "Apr");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        Assert.IsNull(Cell(sheet, "A1").Element(MainNamespace + "f"));
        Assert.AreEqual("SUM(Mar:Apr!A1)", Cell(sheet, "B1").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task ExternalLinksAreRemovedAndTheirFormulasFrozen()
    {
        string input = Path.Combine(testDirectory, "Linked.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><f>[1]Other!A1</f><v>7</v></c><c r="B1"><f>A1+1</f><v>8</v></c></row>""")
            .ExternalLink()
            .Names("""<definedName name="Outside">[1]Other!$A$1</definedName>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        SheetExtractionChanges changes = result.Changes!;
        Assert.IsEmpty(changes.RemovedSheets);
        Assert.AreEqual(1, changes.FrozenFormulas);
        Assert.AreEqual(1, changes.RemovedDefinedNames);
        Assert.AreEqual(1, changes.RemovedExternalLinks);
        Assert.IsFalse(PartExists(result.OutputPath!, ExternalLinkUri));
        XElement workbook = Root(result.OutputPath!, WorkbookUri);
        Assert.IsNull(workbook.Element(MainNamespace + "externalReferences"));
        Assert.IsNull(workbook.Element(MainNamespace + "definedNames"));
        Assert.AreEqual("A1+1", Cell(Root(result.OutputPath!, WorksheetUri(0)), "B1").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task UnusedPivotCachesAreRemovedAndUsedOnesKept()
    {
        string input = Path.Combine(testDirectory, "Pivot.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>2</v></c></row>""")
            .SheetPart("Keep", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("KeptPivot", 1), "rIdPivot")
            .SheetPart("Gone", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable2.xml", PivotTable("GonePivot", 2), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", PivotCache("Keep"), "rIdCache1")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition2.xml", PivotCache("Gone"), "rIdCache2")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/><pivotCache cacheId="2" r:id="rIdCache2"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsTrue(PartExists(result.OutputPath!, "/xl/pivotCache/pivotCacheDefinition1.xml"));
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/pivotCache/pivotCacheDefinition2.xml"));
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/pivotCache/pivotCacheRecords2.xml"));
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/pivotTables/pivotTable2.xml"));
        XElement[] caches = [.. Root(result.OutputPath!, WorkbookUri).Descendants(MainNamespace + "pivotCache")];
        Assert.AreEqual("1", string.Join(',', caches.Select(cache => (string?)cache.Attribute("cacheId"))));
    }

    [TestMethod]
    public async Task KeptPivotTableWhoseCacheReadsARemovedSheetFails()
    {
        string input = Path.Combine(testDirectory, "Pivot.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>2</v></c></row>""")
            .SheetPart("Keep", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("KeptPivot", 1), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", PivotCache("Gone"), "rIdCache1")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "pivot table", "Keep");
    }

    [TestMethod]
    [DataRow("""<definedName name="Src">Keep!$A$1:$A$2</definedName>""", "", true, DisplayName = "name reading a kept sheet")]
    [DataRow("""<definedName name="Src" localSheetId="0">Keep!$A$1:$A$2</definedName>""", "", true, DisplayName = "local name reading a kept sheet")]
    [DataRow("", "Keep", true, DisplayName = "table on a kept sheet")]
    [DataRow("""<definedName name="Src">Gone!$A$1:$A$2</definedName>""", "", false, DisplayName = "name reading a removed sheet")]
    [DataRow("""<definedName name="Src" localSheetId="0">Gone!$A$1:$A$2</definedName>""", "", false, DisplayName = "local name reading a removed sheet")]
    [DataRow("""<definedName name="Inner">Gone!$A$1</definedName><definedName name="Src">Inner</definedName>""", "", false, DisplayName = "name reading a tainted name")]
    [DataRow("", "Gone", false, DisplayName = "table on a removed sheet")]
    [DataRow("", "", false, DisplayName = "missing name")]
    public async Task KeptPivotTableWhoseCacheNamesItsSourceBesideASheetFollowsTheName(string names, string tableSheet, bool succeeds)
    {
        // A worksheetSource may give a name in place of ref, with the sheet of a local name beside
        // it; without --range the name still decides, not the sheet alone.
        string input = Path.Combine(testDirectory, "Pivot.xlsx");
        string cache = PivotCache("Keep").Replace("ref=\"A1:A2\" sheet=\"Keep\"", "sheet=\"Keep\" name=\"Src\"", StringComparison.Ordinal);
        Assert.Contains("name=\"Src\"", cache);
        ExtractTestWorkbook workbook = new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c></row><row r="2"><c r="A2"><v>2</v></c></row>""")
            .SheetPart("Keep", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("KeptPivot", 1), "rIdPivot")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", cache, "rIdCache1")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>""");
        if (names.Length > 0)
        {
            workbook.Names(names);
        }

        if (tableSheet.Length > 0)
        {
            workbook.Table(
                tableSheet,
                $"""<table xmlns="{Main}" id="1" name="Src" displayName="Src" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns></table>""");
        }

        workbook.Save(input);
        LinkPivotTables(input);

        if (succeeds)
        {
            SheetExtractionFileResult result = await ExtractSingle(input, "Keep");
            Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
            StringAssert.Contains(ReadPart(result.OutputPath!, "/xl/pivotCache/pivotCacheDefinition1.xml"), "name=\"Src\"");
        }
        else
        {
            await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "pivot table", "Keep");
        }
    }

    [TestMethod]
    [DataRow("""<c r="A1"><f>Gone!A1</f><v>5</v></c>""", true)]
    [DataRow("""<c r="A1"><f>B1*2</f><v>5</v></c>""", false)]
    public async Task DataTableIsFrozenOnlyWhenAnythingElseIs(string firstCell, bool frozen)
    {
        string input = Path.Combine(testDirectory, "DataTable.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                $"""<row r="1">{firstCell}<c r="B1"><v>2</v></c></row>""" +
                """<row r="2"><c r="B2"><v>1</v></c><c r="C2"><f t="dataTable" ref="C2:C3" dt2D="0" dtr="0" r1="B1"/><v>5</v></c></row>""" +
                """<row r="3"><c r="B3"><v>2</v></c><c r="C3"><v>5</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>5</v></c></row>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(frozen ? 2 : 0, result.Changes!.FrozenFormulas);
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        Assert.AreEqual(frozen, Cell(sheet, "C2").Element(MainNamespace + "f") is null);
        Assert.AreEqual("5", Cell(sheet, "C2").Element(MainNamespace + "v")!.Value);
    }

    [TestMethod]
    public async Task DataTableIsFrozenWhenOnlyATableFormulaDefinitionGoes()
    {
        string input = Path.Combine(testDirectory, "DataTable.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1" t="inlineStr"><is><t>A</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row>""" +
                """<row r="4"><c r="C4"><f t="dataTable" ref="C4:C5" dt2D="0" dtr="0" r1="A2"/><v>5</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Table(
                "Keep",
                $"""<table xmlns="{Main}" id="1" name="T" displayName="T" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="A"><calculatedColumnFormula>Gone!A1</calculatedColumnFormula></tableColumn></tableColumns></table>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.FrozenFormulas);
        Assert.AreEqual(1, result.Changes.RemovedTableFormulaDefinitions);
        Assert.IsNull(Cell(Root(result.OutputPath!, WorksheetUri(0)), "C4").Element(MainNamespace + "f"));
    }

    [TestMethod]
    public async Task SheetDependentFunctionsFreezeCellsAndKeepTheNamesThatCallThem()
    {
        string input = Path.Combine(testDirectory, "SheetFunctions.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f>_xlfn.SHEET(B1)</f><v>1</v></c><c r="B1"><f>Colour</f><v>0</v></c><c r="C1"><f>_xlfn.SHEETS()</f><v>2</v></c><c r="D1"><f>D2+1</f><v>1</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Names("""<definedName name="Colour">GET.CELL(63,Keep!$A$1)</definedName>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(3, result.Changes!.FrozenFormulas);
        Assert.AreEqual(0, result.Changes.RemovedDefinedNames);
        Assert.AreEqual(SheetExtractionEngine.IndirectWarning(3), result.Warnings.Single());
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        Assert.AreEqual("D2+1", Cell(sheet, "D1").Element(MainNamespace + "f")!.Value);
        Assert.AreEqual("Colour", (string?)Root(result.OutputPath!, WorkbookUri).Descendants(MainNamespace + "definedName").Single().Attribute("name"));
    }

    [TestMethod]
    public async Task IndirectInConditionalFormatsAndValidationsStaysWithAWarning()
    {
        string input = Path.Combine(testDirectory, "IndirectLocations.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><v>1</v></c></row>""",
                """<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>INDIRECT("Keep!B1")&gt;1</formula></cfRule></conditionalFormatting>""" +
                """<dataValidations count="1"><dataValidation type="whole" sqref="A1"><formula1>_xlfn.SHEETS()</formula1></dataValidation></dataValidations>""")
            .Sheet("Gone", string.Empty)
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(0, result.Changes!.FrozenFormulas);
        Assert.AreEqual(SheetExtractionEngine.IndirectLocationWarning(2), result.Warnings.Single());
        StringAssert.Contains(result.Warnings.Single(), SheetExtractionEngine.IndirectLocationWarningPhrase);
        StringAssert.Contains(ReadPart(result.OutputPath!, WorksheetUri(0)), "INDIRECT(\"Keep!B1\")");
    }

    [TestMethod]
    [DataRow("Data!$A$1:$A$3", WorkbookFailureKind.None)]
    [DataRow("Gone!$A$1:$A$3", WorkbookFailureKind.UnsupportedWorkbookContent)]
    public async Task ChartSeriesNamesAreReadAsExcelWritesThem(string valuesDefinition, WorkbookFailureKind expected)
    {
        // The c:f text desktop Excel 16 wrote for series that use the workbook-level names Cats
        // and Vals and the sheet-level name LocalVals (plans/extract.md).
        string input = Path.Combine(testDirectory, "ChartNames.xlsx");
        string chart = $"""<c:chartSpace xmlns:c="{Chart}"><c:chart><c:plotArea><c:barChart><c:ser><c:cat><c:numRef><c:f>[0]!Cats</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>[0]!Vals</c:f></c:numRef></c:val></c:ser><c:ser><c:val><c:numRef><c:f>Data!LocalVals</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>""";
        new ExtractTestWorkbook()
            .Sheet("Data", """<row r="1"><c r="A1"><v>1</v></c></row>""", """<drawing r:id="rIdDrawing"/>""")
            .Sheet("Gone", string.Empty)
            .Names(
                """<definedName name="Cats">Data!$C$1:$C$3</definedName>""" +
                """<definedName name="LocalVals" localSheetId="0">Data!$B$1:$B$3</definedName>""" +
                """<definedName name="Vals" localSheetId="0">Data!$D$1:$D$3</definedName>""" +
                $"""<definedName name="Vals">{valuesDefinition}</definedName>""")
            .SheetPart(
                "Data",
                DrawingRelationship,
                DrawingContentType,
                "/xl/drawings/drawing1.xml",
                $"""<xdr:wsDr xmlns:xdr="{Xdr}"/>""",
                "rIdDrawing",
                new PartSpec(null, ChartRelationship, ChartContentType, "/xl/charts/chart1.xml", chart, "rId1", null))
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Data");

        // [0]!Vals is the workbook-level Vals, even on a sheet with a Vals of its own.
        Assert.AreEqual(expected, result.FailureKind, result.ErrorMessage);
        if (expected != WorkbookFailureKind.None)
        {
            StringAssert.Contains(result.ErrorMessage, "[0]!Vals");
        }
    }

    [TestMethod]
    [DataRow("[Book1.xlsx]Keep!PivotTable1", WorkbookFailureKind.None)]
    [DataRow("[Renamed.xlsx]'Keep!x'!PivotTable1", WorkbookFailureKind.None)]
    [DataRow("[Book1.xlsx]'Gone ''x'''!PivotTable1", WorkbookFailureKind.UnsupportedWorkbookContent)]
    [DataRow("[1]Keep!PivotTable1", WorkbookFailureKind.UnsupportedWorkbookContent)]
    [DataRow("PivotTable1", WorkbookFailureKind.UnsupportedWorkbookContent)]
    public async Task PivotChartSourceIsReadAsBookSheetAndPivotTable(string source, WorkbookFailureKind expected)
    {
        string input = Path.Combine(testDirectory, "PivotChart.xlsx");
        string chart = $"""<c:chartSpace xmlns:c="{Chart}"><c:pivotSource><c:name>{Escape(source)}</c:name><c:fmtId val="0"/></c:pivotSource><c:chart/></c:chartSpace>""";
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<drawing r:id="rIdDrawing"/>""")
            .Sheet("Keep!x", string.Empty)
            .Sheet("Gone 'x'", string.Empty)
            .SheetPart(
                "Keep",
                DrawingRelationship,
                DrawingContentType,
                "/xl/drawings/drawing1.xml",
                $"""<xdr:wsDr xmlns:xdr="{Xdr}"/>""",
                "rIdDrawing",
                new PartSpec(null, ChartRelationship, ChartContentType, "/xl/charts/chart1.xml", chart, "rId1", null))
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep", "Keep!x");

        Assert.AreEqual(expected, result.FailureKind, result.ErrorMessage);
        if (expected != WorkbookFailureKind.None)
        {
            StringAssert.Contains(result.ErrorMessage, "pivot chart");
        }
    }

    [TestMethod]
    public async Task ThumbnailAndWebPublishEntriesAreDropped()
    {
        string input = Path.Combine(testDirectory, "Published.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .WorkbookXml(afterNames: """<webPublishing codePage="1252"/><webPublishObjects count="1"><webPublishObject id="1" divId="Gone_1" sourceObject="Gone!A1:B2" destinationFile="C:\Web\Gone.htm"/></webPublishObjects>""")
            .Save(input);
        AddPackagePart(input, "/docProps/thumbnail.jpeg", "image/jpeg", ThumbnailRelationship, [0xFF, 0xD8, 0xFF]);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsFalse(PartExists(result.OutputPath!, "/docProps/thumbnail.jpeg"));
        XElement workbook = Root(result.OutputPath!, WorkbookUri);
        Assert.IsNull(workbook.Element(MainNamespace + "webPublishObjects"));
        Assert.IsNotNull(workbook.Element(MainNamespace + "webPublishing"));
    }

    [TestMethod]
    [DataRow("/xl/model/item.data", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/powerPivotData")]
    [DataRow("/xl/customData/item1.data", "http://schemas.microsoft.com/office/2007/relationships/powerPivotData")]
    public async Task DataModelFailsTheFile(string uri, string relationshipType)
    {
        string input = Path.Combine(testDirectory, "Model.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty)
            .WorkbookPart(relationshipType, "application/vnd.openxmlformats-officedocument.model+data", uri, "<model/>", "rIdModel")
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "data model", "Keep");
    }

    [TestMethod]
    [DataRow("/")]
    [DataRow("../../..")]
    [DataRow("http://example.com/x.xml")]
    public async Task UnresolvableRelationshipTargetIsAnInvalidWorkbook(string target)
    {
        string input = Path.Combine(testDirectory, "Target.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).Sheet("Gone", string.Empty).Save(input);
        using (System.IO.Compression.ZipArchive archive = System.IO.Compression.ZipFile.Open(input, System.IO.Compression.ZipArchiveMode.Update))
        {
            System.IO.Compression.ZipArchiveEntry entry = archive.CreateEntry("xl/worksheets/_rels/sheet1.xml.rels");
            using StreamWriter writer = new(entry.Open());
            writer.Write($"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{DrawingRelationship}" Target="{target}"/></Relationships>""");
        }

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.InvalidWorkbook, result.FailureKind, result.ErrorMessage);
    }

    [TestMethod]
    public async Task ActiveTabMovesToAKeptVisibleSheet()
    {
        string input = Path.Combine(testDirectory, "Views.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Hidden", string.Empty, state: "hidden")
            .Sheet("Gone", string.Empty)
            .Sheet("Keep", string.Empty)
            .WorkbookXml(before: """<bookViews><workbookView activeTab="1" firstSheet="1"/></bookViews>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Hidden", "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        XElement view = Root(result.OutputPath!, WorkbookUri).Descendants(MainNamespace + "workbookView").Single();
        Assert.AreEqual("1", (string?)view.Attribute("activeTab"));
        Assert.AreEqual("1", (string?)view.Attribute("firstSheet"));
    }

    [TestMethod]
    [DataRow("""<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Gone!A1&gt;1</formula></cfRule></conditionalFormatting>""", "conditional format")]
    [DataRow("""<conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="num" val="Gone!$A$1"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>""", "conditional format")]
    [DataRow("""<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>Gone!$A$1:$A$3</formula1></dataValidation></dataValidations>""", "data validation")]
    [DataRow("""<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Gone!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>""", "data validation")]
    [DataRow("""<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Gone!A1:D1</xm:f><xm:sqref>B1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>""", "sparkline")]
    [DataRow("""<mc:AlternateContent><mc:Choice Requires="x14"><controls><control shapeId="1025" r:id="rId9" name="List"><controlPr linkedCell="Gone!A1"/></control></controls></mc:Choice></mc:AlternateContent>""", "form control")]
    [DataRow("""<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Gone!A1&gt;"</formula></cfRule></conditionalFormatting>""", "conditional format")]
    public async Task TaintedWorksheetLocationFailsTheFile(string after, string description)
    {
        string input = Path.Combine(testDirectory, "Location.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""", after)
            .Sheet("Gone", string.Empty)
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, description, "Keep");
    }

    [TestMethod]
    public async Task ChartThatReadsARemovedSheetFailsTheFile()
    {
        string input = Path.Combine(testDirectory, "Chart.xlsx");
        string chart = $"""<c:chartSpace xmlns:c="{Chart}"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>Gone!$A$1:$A$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>""";
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<drawing r:id="rIdDrawing"/>""")
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                DrawingRelationship,
                DrawingContentType,
                "/xl/drawings/drawing1.xml",
                $"""<xdr:wsDr xmlns:xdr="{Xdr}"/>""",
                "rIdDrawing",
                new PartSpec(null, ChartRelationship, ChartContentType, "/xl/charts/chart1.xml", chart, "rId1", null))
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "chart", "Keep");
    }

    [TestMethod]
    public async Task ShapeTextLinkToARemovedSheetFailsTheFile()
    {
        string input = Path.Combine(testDirectory, "Shape.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<drawing r:id="rIdDrawing"/>""")
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                DrawingRelationship,
                DrawingContentType,
                "/xl/drawings/drawing1.xml",
                $"""<xdr:wsDr xmlns:xdr="{Xdr}"><xdr:twoCellAnchor><xdr:sp macro="" textlink="Gone!$A$1"/></xdr:twoCellAnchor></xdr:wsDr>""",
                "rIdDrawing")
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "shape text link", "Keep");
    }
    [TestMethod]
    public async Task LinkedPicturesOfARemovedSheetFailTheFile()
    {
        string camera = Path.Combine(testDirectory, "Camera.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<drawing r:id="rIdDrawing"/>""")
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                DrawingRelationship,
                DrawingContentType,
                "/xl/drawings/drawing1.xml",
                $$"""<xdr:wsDr xmlns:xdr="{{Xdr}}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"><a:extLst><a:ext uri="{84589F7E-364E-4C9E-8A38-B11213B215E9}"><a14:cameraTool xmlns:a14="{{A14}}" cellRange="Gone!$A$1:$B$2" spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvPicPr></xdr:pic></xdr:twoCellAnchor></xdr:wsDr>""",
                "rIdDrawing")
            .Save(camera);
        string vml = Path.Combine(testDirectory, "PictureVml.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<legacyDrawing r:id="rIdVml"/>""")
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                RelationshipNamespace + "/vmlDrawing",
                "application/vnd.openxmlformats-officedocument.vmlDrawing",
                "/xl/drawings/vmlDrawing1.vml",
                """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Pict"><x:FmlaPict>Gone!$A$1:$B$2</x:FmlaPict></x:ClientData></v:shape></xml>""",
                "rIdVml")
            .Save(vml);

        await AssertFailsWithoutOutput(camera, WorkbookFailureKind.UnsupportedWorkbookContent, "linked picture", "Keep");
        await AssertFailsWithoutOutput(vml, WorkbookFailureKind.UnsupportedWorkbookContent, "linked picture", "Keep");
    }

    [TestMethod]
    public async Task FormControlLinksInControlPropertiesAndVmlFailTheFile()
    {
        string controls = Path.Combine(testDirectory, "Controls.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty)
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                RelationshipNamespace + "/ctrlProp",
                "application/vnd.ms-excel.controlproperties+xml",
                "/xl/ctrlProps/ctrlProp1.xml",
                $"""<formControlPr xmlns="{X14}" objectType="Drop" fmlaRange="Gone!$A$1:$A$3"/>""",
                "rIdControl")
            .Save(controls);
        string vml = Path.Combine(testDirectory, "Vml.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<legacyDrawing r:id="rIdVml"/>""")
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                RelationshipNamespace + "/vmlDrawing",
                "application/vnd.openxmlformats-officedocument.vmlDrawing",
                "/xl/drawings/vmlDrawing1.vml",
                """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Checkbox"><x:FmlaLink>Gone!$B$2</x:FmlaLink></x:ClientData></v:shape></xml>""",
                "rIdVml")
            .Save(vml);

        await AssertFailsWithoutOutput(controls, WorkbookFailureKind.UnsupportedWorkbookContent, "form control", "Keep");
        await AssertFailsWithoutOutput(vml, WorkbookFailureKind.UnsupportedWorkbookContent, "form control", "Keep");
    }

    [TestMethod]
    public async Task SlicerCacheFailsTheFile()
    {
        string input = Path.Combine(testDirectory, "Slicer.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty)
            .WorkbookPart(
                "http://schemas.microsoft.com/office/2007/relationships/slicerCache",
                "application/vnd.ms-excel.slicerCache+xml",
                "/xl/slicerCaches/slicerCache1.xml",
                $"""<slicerCacheDefinition xmlns="{X14}" name="Slicer_A" sourceName="A"/>""",
                "rIdSlicer")
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "slicers", "Keep");
    }

    [TestMethod]
    public async Task NamingAChartSheetFailsTheFile()
    {
        string input = Path.Combine(testDirectory, "ChartSheet.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).ChartSheet("Graph").Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "chart sheet", "Keep", "Graph");
    }

    [TestMethod]
    public async Task UnnamedChartSheetIsRemoved()
    {
        string input = Path.Combine(testDirectory, "ChartSheet.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).ChartSheet("Graph").Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/chartsheets/sheet2.xml"));
    }

    [TestMethod]
    public async Task MissingSheetNamesFailListingEveryOne()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).Save(input);

        SheetExtractionFileResult result = await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidInput, "'Nope', 'Gone'", "Keep", "Nope", "Gone");

        Assert.AreEqual("The workbook has no sheet named 'Nope', 'Gone'.", result.ErrorMessage);
    }

    [TestMethod]
    public async Task KeepingOnlyHiddenSheetsFails()
    {
        string input = Path.Combine(testDirectory, "Hidden.xlsx");
        new ExtractTestWorkbook().Sheet("Visible", string.Empty).Sheet("Hidden", string.Empty, state: "veryHidden").Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidInput, "hidden", "Hidden");
    }

    [TestMethod]
    public async Task FormulaToFreezeWithoutCachedValueFails()
    {
        string input = Path.Combine(testDirectory, "Uncalculated.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><f>1+1</f></c><c r="B1"><f>Gone!A1</f><v></v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Save(input);

        SheetExtractionFileResult result = await AssertFailsWithoutOutput(input, WorkbookFailureKind.MissingCachedValue, "'B1'", "Keep");

        StringAssert.StartsWith(result.ErrorMessage, "Worksheet 'Keep', cell 'B1' has a formula but no cached value.");
    }

    [TestMethod]
    public async Task EmptyTextResultIsAValidValueToFreeze()
    {
        string input = Path.Combine(testDirectory, "Text.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1" t="str"><f>Gone!A1&amp;""</f><v></v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.FrozenFormulas);
    }

    [TestMethod]
    public async Task ReportsIndirectHyperlinkVbaAndManualCalculationWarnings()
    {
        string input = Path.Combine(testDirectory, "Warnings.xlsm");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f>INDIRECT("Keep!B1")</f><v>1</v></c><c r="B1"><f>indirect(A2)+1</f><v>2</v></c></row>""",
                """<hyperlinks><hyperlink ref="C1" location="'Gone'!A1" display="go"/><hyperlink ref="C2" location="Keep!A1" display="stay"/></hyperlinks>""")
            .Sheet("Gone", string.Empty)
            .WorkbookXml(afterNames: """<calcPr calcId="191029" calcMode="manual"/>""")
            .Macros()
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(2, result.Changes!.FrozenFormulas);
        Assert.AreEqual(
            string.Join(
                '\n',
                CachedFormulaValue.ManualCalculationWarning,
                "2 formulas were replaced by their saved values because they call INDIRECT, whose target cannot be checked.",
                "1 hyperlinks point to removed sheets and no longer lead anywhere.",
                "The VBA project was removed; use the keep-vba option to keep it."),
            string.Join('\n', result.Warnings));
        Assert.IsFalse(PartExists(result.OutputPath!, VbaProjectUri));
        StringAssert.Contains(ReadPart(result.OutputPath!, WorksheetUri(0)), "location=\"'Gone'!A1\"");
    }

    [TestMethod]
    public async Task EveryWorkbookOfTheBatchIsProcessed()
    {
        string first = Path.Combine(testDirectory, "First.xlsx");
        string second = Path.Combine(testDirectory, "Second.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).Sheet("Gone", string.Empty).Save(first);
        new ExtractTestWorkbook().Sheet("Other", string.Empty).Save(second);

        SheetExtractionBatchResult batch = await SheetExtractionEngine.ExtractAsync(
            new SheetExtractionRequest([first, second], outputDirectory, ["Keep"]));

        Assert.AreEqual(1, batch.SucceededCount);
        Assert.AreEqual(WorkbookFailureKind.InvalidInput, batch.Files[1].FailureKind);
    }

    [TestMethod]
    [DataRow(new string[] { }, "At least one sheet")]
    [DataRow(new string[] { "Keep", " " }, "blank")]
    [DataRow(new string[] { "Keep", "KEEP" }, "Sheet 'KEEP' was named more than once.")]
    public void RequestRejectsInvalidSheetLists(string[] sheets, string message)
    {
        ArgumentException exception = Assert.ThrowsExactly<ArgumentException>(
            () => new SheetExtractionRequest(["Book.xlsx"], outputDirectory, sheets));

        StringAssert.Contains(exception.Message, message);
    }

    [TestMethod]
    public async Task PreCanceledRequestPublishesNothing()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).Save(input);
        using CancellationTokenSource cancellation = new();
        cancellation.Cancel();

        await Assert.ThrowsAsync<OperationCanceledException>(() => SheetExtractionEngine.ExtractAsync(
            new SheetExtractionRequest([input], outputDirectory, ["Keep"]),
            cancellationToken: cancellation.Token));

        Assert.IsFalse(Directory.Exists(outputDirectory));
    }

    [TestMethod]
    public async Task CancellationKeepsFilesPublishedBeforeItAndLeavesNoStagingFiles()
    {
        string first = Path.Combine(testDirectory, "First.xlsx");
        string second = Path.Combine(testDirectory, "Second.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", """<row r="1"><c r="A1"><f>Gone!A1</f><v>1</v></c></row>""").Sheet("Gone", string.Empty).Save(first);
        new ExtractTestWorkbook().Sheet("Keep", """<row r="1"><c r="A1"><f>Gone!A1</f><v>1</v></c></row>""").Sheet("Gone", string.Empty).Save(second);
        byte[] secondBefore = await File.ReadAllBytesAsync(second);
        using CancellationTokenSource cancellation = new();
        InlineProgress progress = new(update =>
        {
            if (update.InputPath == second && update.Stage == WorkbookStage.ProcessingWorksheet)
            {
                cancellation.Cancel();
            }
        });

        SheetExtractionCanceledException canceled = await Assert.ThrowsExactlyAsync<SheetExtractionCanceledException>(
            () => SheetExtractionEngine.ExtractAsync(
                new SheetExtractionRequest([first, second], outputDirectory, ["Keep"]),
                progress,
                cancellation.Token));

        Assert.AreEqual(first, canceled.CompletedResult.Files.Single().InputPath);
        Assert.IsTrue(canceled.CompletedResult.Files.Single().Succeeded);
        CollectionAssert.AreEqual(secondBefore, await File.ReadAllBytesAsync(second));
        Assert.AreEqual("First_시트추출.xlsx", Path.GetFileName(Directory.EnumerateFiles(outputDirectory).Single()));
    }

    [TestMethod]
    [DataRow("Gone!A1:A3", 4, 1)]
    [DataRow("B1:B3", 0, 0)]
    public async Task SpillReferencesFreezeWhenADynamicArrayAnchorFreezes(string anchorFormula, int frozen, int removedNames)
    {
        // As Excel 16 writes them: A1# and E1# are _xlfn.ANCHORARRAY, in cells and in a name.
        string input = Path.Combine(testDirectory, "Spill.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                $"""<row r="1"><c r="A1"><f t="array" ref="A1:A3">{anchorFormula}</f><v>1</v></c><c r="B1"><v>1</v></c><c r="C1"><f>SUM(_xlfn.ANCHORARRAY(A1))</f><v>6</v></c>""" +
                """<c r="D1"><f>SUM(E1:E3)</f><v>6</v></c><c r="E1"><f t="array" ref="E1:E3">_xlfn.SEQUENCE(3)</f><v>1</v></c><c r="F1"><f>SUM(_xlfn.ANCHORARRAY(E1))</f><v>6</v></c>""" +
                """<c r="H1"><f>SUM(SpillName)</f><v>6</v></c></row>""" +
                """<row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>2</v></c><c r="E2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>3</v></c><c r="E3"><v>3</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>""")
            .Names("""<definedName name="SpillName">_xlfn.ANCHORARRAY(Keep!$E$1)</definedName>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(frozen, result.Changes!.FrozenFormulas);
        Assert.AreEqual(removedNames, result.Changes.RemovedDefinedNames);
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        foreach (string reference in new[] { "C1", "F1", "H1" })
        {
            Assert.AreEqual(frozen > 0, Cell(sheet, reference).Element(MainNamespace + "f") is null, reference);
        }

        Assert.AreEqual("SUM(E1:E3)", Cell(sheet, "D1").Element(MainNamespace + "f")!.Value);
        Assert.AreEqual("_xlfn.SEQUENCE(3)", Cell(sheet, "E1").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    public async Task SpillReferenceOutsideTheCellsFailsWhenAnAnchorFreezes()
    {
        string input = Path.Combine(testDirectory, "Spill.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f t="array" ref="A1:A2">Gone!A1:A2</f><v>1</v></c><c r="E1"><f t="array" ref="E1:E2">_xlfn.SEQUENCE(2)</f><v>1</v></c></row>""" +
                """<row r="2"><c r="A2"><v>2</v></c><c r="E2"><v>2</v></c></row>""",
                """<conditionalFormatting sqref="B1"><cfRule type="expression" priority="1"><formula>ROWS(_xlfn.ANCHORARRAY(E1))&gt;1</formula></cfRule></conditionalFormatting>""")
            .Sheet("Gone", string.Empty)
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "ANCHORARRAY", "Keep");
    }

    [TestMethod]
    public async Task NameReadingTheSheetItIsUsedOnStays()
    {
        // "!$B$1" has no sheet: it reads B1 of whichever sheet uses the name.
        string input = Path.Combine(testDirectory, "Relative.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><f>Here*2</f><v>4</v></c><c r="B1"><v>2</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .Names("""<definedName name="Here">!$B$1</definedName>""")
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(0, result.Changes!.FrozenFormulas);
        Assert.AreEqual(0, result.Changes.RemovedDefinedNames);
        Assert.AreEqual("Here*2", Cell(Root(result.OutputPath!, WorksheetUri(0)), "A1").Element(MainNamespace + "f")!.Value);
    }

    [TestMethod]
    [DataRow("""<cacheSource type="external" connectionId="1"/>""")]
    [DataRow("""<cacheSource type="consolidation"><consolidation><rangeSets count="1"><rangeSet ref="A1:A2" sheet="Gone"/></rangeSets></consolidation></cacheSource>""")]
    [DataRow("""<cacheSource type="scenario"/>""")]
    [DataRow("""<cacheSource type="worksheet"><worksheetSource ref="A1:A2" sheet="Sheet1" r:id="rIdBook"/></cacheSource>""")]
    public async Task UnusedPivotCacheIsKeptUnlessItsSourceIsInTheWorkbook(string cacheSource)
    {
        string input = Path.Combine(testDirectory, "Cube.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>2</v></c></row>""")
            .SheetPart("Gone", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable2.xml", PivotTable("GonePivot", 2), "rIdPivot")
            .WorkbookPart(
                PivotCacheRelationship,
                PivotCacheContentType,
                "/xl/pivotCache/pivotCacheDefinition2.xml",
                $"""<pivotCacheDefinition xmlns="{Main}" xmlns:r="{RelationshipNamespace}" r:id="rId1">{cacheSource}<cacheFields count="1"><cacheField name="A"/></cacheFields></pivotCacheDefinition>""",
                "rIdCache2")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="2" r:id="rIdCache2"/></pivotCaches>""")
            .Save(input);
        LinkPivotTables(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/pivotTables/pivotTable2.xml"));
        Assert.IsTrue(PartExists(result.OutputPath!, "/xl/pivotCache/pivotCacheDefinition2.xml"));
        Assert.AreEqual("2", (string?)Root(result.OutputPath!, WorkbookUri).Descendants(MainNamespace + "pivotCache").Single().Attribute("cacheId"));
    }

    [TestMethod]
    public async Task PivotTablesOwnedByTheWorkbookFailTheFile()
    {
        string input = Path.Combine(testDirectory, "WorkbookPivot.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty)
            .Sheet("Gone", string.Empty)
            .WorkbookXml(afterNames: """<extLst><ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:pivotTableReferences><x15:pivotTableReference r:id="rIdModelPivot"/></x15:pivotTableReferences></ext></extLst>""")
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "pivot tables outside its sheets", "Keep");
    }

    [TestMethod]
    public async Task HyperlinkWithATargetIsNotAPlaceInThisWorkbook()
    {
        string input = Path.Combine(testDirectory, "Links.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                string.Empty,
                """<hyperlinks><hyperlink ref="A1" r:id="rIdWeb" location="Gone!A1" display="other file"/></hyperlinks>""")
            .Sheet("Gone", string.Empty)
            .Save(input);
        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(input, FileMode.Open, FileAccess.ReadWrite))
        {
            package.GetPart(new Uri(WorksheetUri(0), UriKind.Relative)).CreateRelationship(
                new Uri("file:///C:/Other.xlsx", UriKind.Absolute),
                System.IO.Packaging.TargetMode.External,
                RelationshipNamespace + "/hyperlink",
                "rIdWeb");
        }

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsEmpty(result.Warnings);
    }

    [TestMethod]
    public async Task AdjacentVmlFormulasAreEachRead()
    {
        string input = Path.Combine(testDirectory, "Vml.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<legacyDrawing r:id="rIdVml"/>""")
            .Sheet("Gone", string.Empty)
            .SheetPart(
                "Keep",
                RelationshipNamespace + "/vmlDrawing",
                "application/vnd.openxmlformats-officedocument.vmlDrawing",
                "/xl/drawings/vmlDrawing1.vml",
                """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Drop"><x:FmlaLink>Keep!$B$2</x:FmlaLink><x:FmlaRange>Gone!$A$1:$A$3</x:FmlaRange></x:ClientData></v:shape></xml>""",
                "rIdVml")
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "Gone!$A$1:$A$3", "Keep");
    }

    [TestMethod]
    public async Task RewrittenPartKeepsCommentsAndProcessingInstructionsAroundItsRoot()
    {
        string input = Path.Combine(testDirectory, "Comments.xlsx");
        new ExtractTestWorkbook().Sheet("Keep", string.Empty).Sheet("Gone", string.Empty).Save(input);
        string workbook = ReadPart(input, WorkbookUri);
        int root = workbook.IndexOf("<workbook", StringComparison.Ordinal);
        ReplacePart(input, WorkbookUri, $"{workbook[..root]}<?mso-application progid=\"Excel.Sheet\"?><!-- before -->{workbook[root..]}<!-- after -->");

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        string output = ReadPart(result.OutputPath!, WorkbookUri);
        StringAssert.StartsWith(output, "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<?mso-application progid=\"Excel.Sheet\"?><!-- before --><workbook");
        StringAssert.EndsWith(output, "</workbook><!-- after -->");
    }

    [TestMethod]
    [DataRow(new[] { "Keep" }, DisplayName = "a sheet removed")]
    [DataRow(new[] { "Keep", "Gone" }, DisplayName = "every sheet kept")]
    public async Task VbaProjectAndItsSignaturesAreRemovedByDefault(string[] sheets)
    {
        string input = Path.Combine(testDirectory, "Macro.xlsm");
        MacroWorkbook().Save(input);
        AddSignatures(input);
        string workbookContentType = ContentType(input, WorkbookUri);

        SheetExtractionFileResult result = await ExtractSingle(input, sheets);

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(Path.Combine(outputDirectory, "Macro_시트추출.xlsm"), result.OutputPath);
        Assert.IsTrue(result.Changes!.RemovedVbaProject);
        Assert.AreEqual("The VBA project was removed; use the keep-vba option to keep it.", string.Join('\n', result.Warnings));
        string output = result.OutputPath!;
        Assert.AreEqual(workbookContentType, ContentType(output, WorkbookUri));
        foreach (string uri in ProjectParts)
        {
            Assert.IsFalse(PartExists(output, uri), uri);
        }

        Assert.DoesNotContain("vbaProject", ReadPart(output, "/xl/_rels/workbook.xml.rels"));
        Assert.Contains("codeName=\"ThisWorkbook\"", ReadPart(output, WorkbookUri));
    }

    [TestMethod]
    public async Task KeepVbaKeepsTheProjectByteForByte()
    {
        string input = Path.Combine(testDirectory, "Macro.xlsm");
        MacroWorkbook().Save(input);
        AddSignatures(input);

        SheetExtractionFileResult removingSheets = await ExtractSingle(input, keepVbaProject: true, "Keep");
        SheetExtractionFileResult keepingSheets = await ExtractSingle(input, keepVbaProject: true, "Keep", "Gone");

        Assert.AreEqual(WorkbookFailureKind.None, removingSheets.FailureKind, removingSheets.ErrorMessage);
        Assert.IsFalse(removingSheets.Changes!.RemovedVbaProject);
        Assert.AreEqual(
            "The VBA project was kept unchanged and its code was not checked; macros that refer to removed sheets will fail.",
            string.Join('\n', removingSheets.Warnings));
        foreach (string uri in ProjectParts)
        {
            CollectionAssert.AreEqual(PartBytes(input, uri), PartBytes(removingSheets.OutputPath!, uri), uri);
        }

        Assert.AreEqual(WorkbookFailureKind.None, keepingSheets.FailureKind, keepingSheets.ErrorMessage);
        Assert.IsFalse(keepingSheets.Changes!.RemovedVbaProject);
        Assert.IsEmpty(keepingSheets.Warnings);
    }

    [TestMethod]
    public async Task MacroCallersOnKeptSheetsAreCountedWhenTheProjectIsRemoved()
    {
        string input = Path.Combine(testDirectory, "Callers.xlsm");
        string drawing =
            $$"""<xdr:wsDr xmlns:xdr="{{Xdr}}" xmlns:mc="{{Mc}}" xmlns:a14="{{A14}}">""" +
            """<xdr:twoCellAnchor><xdr:sp macro="ShapeMacro" textlink=""/></xdr:twoCellAnchor>""" +
            """<xdr:twoCellAnchor><xdr:pic macro="[0]!PictureMacro"/></xdr:twoCellAnchor>""" +
            """<xdr:twoCellAnchor><xdr:sp macro="" textlink=""/></xdr:twoCellAnchor>""" +
            """<mc:AlternateContent><mc:Choice Requires="a14"><xdr:twoCellAnchor><xdr:sp macro="Twice"/></xdr:twoCellAnchor></mc:Choice>""" +
            """<mc:Fallback><xdr:twoCellAnchor><xdr:sp macro="Twice"/></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent></xdr:wsDr>""";
        const string Vml =
            """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">""" +
            """<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Button"><x:FmlaMacro>FormButtonMacro</x:FmlaMacro></x:ClientData></v:shape>""" +
            """<v:shape id="_x0000_s1026"><x:ClientData ObjectType="Checkbox"/></v:shape></xml>""";

        // Legacy VML that is not well-formed XML, as Excel sometimes writes it.
        const string LooseVml =
            """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><div>a<br></div>""" +
            """<x:ClientData ObjectType="Button"><x:FmlaMacro>Loose</x:FmlaMacro></x:ClientData></v:shape>""" +
            """<v:shape><x:ClientData ObjectType="Button"><x:FmlaMacro></x:FmlaMacro></x:ClientData></v:shape></xml>""";
        MacroWorkbook()
            .Sheet(
                "Keep2",
                string.Empty,
                """<legacyDrawing r:id="rIdVml"/><controls><control shapeId="1025" r:id="rIdCtrl" name="Button 1"><controlPr macro="FormButtonMacro"/></control></controls>""")
            .Sheet("Keep3", string.Empty, """<legacyDrawing r:id="rIdVml"/>""")
            .SheetPart("Keep", DrawingRelationship, DrawingContentType, "/xl/drawings/drawing1.xml", drawing, "rIdDrawing")
            .SheetPart(
                "Keep",
                RelationshipNamespace + "/control",
                "application/vnd.ms-office.activeX+xml",
                "/xl/activeX/activeX1.xml",
                """<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" ax:classid="{D7053240-CE69-11CD-A777-00DD01143C57}"/>""",
                "rIdActiveX")
            .SheetPart("Keep2", VmlRelationship, VmlContentType, "/xl/drawings/vmlDrawing1.vml", Vml, "rIdVml")
            .SheetPart(
                "Keep2",
                RelationshipNamespace + "/ctrlProp",
                "application/vnd.ms-excel.controlproperties+xml",
                "/xl/ctrlProps/ctrlProp1.xml",
                $"""<formControlPr xmlns="{X14}" objectType="Button" lockText="1"/>""",
                "rIdCtrl")
            .SheetPart("Keep3", VmlRelationship, VmlContentType, "/xl/drawings/vmlDrawing2.vml", LooseVml, "rIdVml")
            .SheetPart(
                "Gone",
                DrawingRelationship,
                DrawingContentType,
                "/xl/drawings/drawing2.xml",
                $"""<xdr:wsDr xmlns:xdr="{Xdr}"><xdr:twoCellAnchor><xdr:sp macro="GoneMacro"/></xdr:twoCellAnchor></xdr:wsDr>""",
                "rIdDrawing")
            .Save(input);
        AddPackagePart(
            input,
            "/customUI/customUI14.xml",
            "application/xml",
            "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility",
            Encoding.UTF8.GetBytes("""<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="t" label="T"><group id="g" label="G"><button id="b" label="Run" onAction="RunIt"/></group></tab></tabs></ribbon></customUI>"""));

        SheetExtractionFileResult removed = await ExtractSingle(input, "Keep", "Keep2", "Keep3");
        SheetExtractionFileResult kept = await ExtractSingle(input, keepVbaProject: true, "Keep", "Keep2", "Keep3");

        // ShapeMacro, PictureMacro, Twice once, the ActiveX control, FormButtonMacro once, Loose.
        Assert.AreEqual(WorkbookFailureKind.None, removed.FailureKind, removed.ErrorMessage);
        Assert.AreEqual(
            string.Join(
                '\n',
                "The VBA project was removed; use the keep-vba option to keep it.",
                "6 shapes or controls on the kept sheets no longer run their macros, which were in the removed VBA project.",
                "The workbook's custom ribbon was kept, but its buttons that call macros no longer work without the removed VBA project."),
            string.Join('\n', removed.Warnings));
        Assert.IsTrue(PartExists(removed.OutputPath!, "/customUI/customUI14.xml"));
        Assert.IsTrue(PartExists(removed.OutputPath!, "/xl/activeX/activeX1.xml"));
        Assert.Contains("macro=\"ShapeMacro\"", ReadPart(removed.OutputPath!, "/xl/drawings/drawing1.xml"));
        Assert.AreEqual(WorkbookFailureKind.None, kept.FailureKind, kept.ErrorMessage);
        Assert.AreEqual(
            "The VBA project was kept unchanged and its code was not checked; macros that refer to removed sheets will fail.",
            string.Join('\n', kept.Warnings));
    }

    [TestMethod]
    [DataRow("""<button id="b" label="Bold" imageMso="Bold"/>""", false, DisplayName = "built-in controls only")]
    [DataRow("""<button id="b" label="Run" getEnabled="IsEnabled"/>""", true, DisplayName = "a get callback")]
    public void CustomUiCountsOnlyWhenItNamesACallback(string control, bool expected)
    {
        string input = Path.Combine(testDirectory, "Ribbon.xlsm");
        MacroWorkbook().Save(input);
        AddPackagePart(
            input,
            "/customUI/customUI.xml",
            "application/xml",
            "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility",
            Encoding.UTF8.GetBytes($"""<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad=""><ribbon><tabs><tab idMso="TabHome"><group id="g" label="G">{control}</group></tab></tabs></ribbon></customUI>"""));
        using Package package = Package.Open(input, FileMode.Open, FileAccess.Read, FileShare.Read);

        Assert.AreEqual(expected, ExtractVbaProject.HasCustomUiCallbacks(package));
    }

    [TestMethod]
    [DataRow("ExtractMacroCallers.xlsm")]
    [DataRow("ExtractMacroCallers.xlsb")]
    public async Task ExcelSavedMacroCallersCountOnceEach(string fixture)
    {
        // Keep has a form button and a rectangle with macros, a plain rectangle, and a check box;
        // Gone has a rectangle with a macro. Excel writes no project for these, so one is added.
        string input = XlsbTestFiles.Copy(fixture, testDirectory);
        string workbookUri = fixture.EndsWith(".xlsb", StringComparison.Ordinal) ? XlsbTestFiles.WorkbookUri : WorkbookUri;
        XlsbTestFiles.AddPart(input, VbaProjectUri, "application/vnd.ms-office.vbaProject", OpenXmlExtractWorkbook.VbaProjectRelationship, workbookUri, [0xD0, 0xCF]);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep", "Keep2");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.IsTrue(result.Changes!.RemovedVbaProject);
        Assert.AreEqual(
            string.Join('\n', SheetExtractionEngine.VbaProjectRemovedWarning(), SheetExtractionEngine.MacroCallerWarning(2)),
            string.Join('\n', result.Warnings));
    }

    [TestMethod]
    [DataRow("ExtractUserFunctions.xlsm")]
    [DataRow("ExtractUserFunctions.xlsb")]
    public async Task UserFunctionCallsFreezeWhenTheProjectIsRemoved(string fixture)
    {
        // Keep calls MyFunc directly (A1, A2), through UdfName (A3), inside LET (A11), and beside a
        // spill reference (A12), and OtherFunc inside IFERROR (A10); A4 to A7 call XLOOKUP, SUM,
        // CONVERT, and LET; A8 reads Gone; A9 reads Keep2; B3 spills SEQUENCE. Two of B1's three
        // conditional formats call MyFunc, one through UdfName.
        string input = UserFunctionWorkbook(fixture, withProject: true);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep", "Keep2");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(7, result.Changes!.FrozenFormulas);
        Assert.AreEqual(0, result.Changes.RemovedDefinedNames);
        Assert.AreEqual(
            string.Join(
                '\n',
                SheetExtractionEngine.UserFunctionWarning(6),
                SheetExtractionEngine.VbaProjectRemovedWarning(),
                SheetExtractionEngine.UserFunctionLocationWarning(2)),
            string.Join('\n', result.Warnings));
        Assert.AreEqual("A4,A5,A6,A7,A9," + SpillCells(fixture), string.Join(",", FormulaCells(result.OutputPath!)));
        Assert.Contains("UdfName", DefinedNameList(result.OutputPath!));
    }

    [TestMethod]
    [DataRow("ExtractUserFunctions.xlsm", true)]
    [DataRow("ExtractUserFunctions.xlsb", true)]
    [DataRow("ExtractUserFunctions.xlsm", false)]
    [DataRow("ExtractUserFunctions.xlsb", false)]
    public async Task UserFunctionCallsStayWithKeepVbaOrWithoutAProject(string fixture, bool withProject)
    {
        string input = UserFunctionWorkbook(fixture, withProject);

        SheetExtractionFileResult result = await ExtractSingle(input, keepVbaProject: withProject, "Keep", "Keep2");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.FrozenFormulas);
        Assert.AreEqual(
            withProject ? SheetExtractionEngine.VbaProjectKeptWarning() : string.Empty,
            string.Join('\n', result.Warnings));
        Assert.AreEqual("A1,A10,A11,A12,A2,A3,A4,A5,A6,A7,A9," + SpillCells(fixture), string.Join(",", FormulaCells(result.OutputPath!)));
    }

    [TestMethod]
    public async Task UserFunctionFreezeAlsoFreezesTheDataTable()
    {
        string input = Path.Combine(testDirectory, "UserFunctionDataTable.xlsm");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f>_xludf.Old(B1)</f><v>5</v></c><c r="B1"><v>2</v></c></row>""" +
                """<row r="2"><c r="B2"><v>1</v></c><c r="C2"><f t="dataTable" ref="C2:C3" dt2D="0" dtr="0" r1="B1"/><v>5</v></c></row>""" +
                """<row r="3"><c r="B3"><v>2</v></c><c r="C3"><v>5</v></c></row>""")
            .Macros()
            .Save(input);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(2, result.Changes!.FrozenFormulas);
        Assert.AreEqual(SheetExtractionEngine.UserFunctionWarning(1), result.Warnings[0]);
        XElement sheet = Root(result.OutputPath!, WorksheetUri(0));
        Assert.IsNull(Cell(sheet, "C2").Element(MainNamespace + "f"));
    }

    [TestMethod]
    public async Task UserFunctionCallWithoutASavedValueFailsTheFile()
    {
        string input = Path.Combine(testDirectory, "UserFunctionNoValue.xlsm");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><f>MyFunc(1)</f></c></row>""")
            .Macros()
            .Save(input);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.MissingCachedValue, "A1", "Keep");
    }

    [TestMethod]
    public void UnreadableCustomUiCountsAsCallingMacros()
    {
        string input = Path.Combine(testDirectory, "Ribbon.xlsm");
        MacroWorkbook().Save(input);
        AddPackagePart(
            input,
            "/customUI/customUI14.xml",
            "application/xml",
            "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility",
            Encoding.UTF8.GetBytes("""<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon>"""));
        using Package package = Package.Open(input, FileMode.Open, FileAccess.Read, FileShare.Read);

        Assert.IsTrue(ExtractVbaProject.HasCustomUiCallbacks(package));
    }

    // Keep and Gone, with a VBA project and the code name Excel writes when a project exists.
    // The Excel-saved user-function fixture, with a synthetic VBA project when asked.
    private string UserFunctionWorkbook(string fixture, bool withProject)
    {
        string input = XlsbTestFiles.Copy(fixture, testDirectory);
        if (withProject)
        {
            string workbookUri = fixture.EndsWith(".xlsb", StringComparison.Ordinal) ? XlsbTestFiles.WorkbookUri : WorkbookUri;
            XlsbTestFiles.AddPart(input, VbaProjectUri, "application/vnd.ms-office.vbaProject", OpenXmlExtractWorkbook.VbaProjectRelationship, workbookUri, [0xD0, 0xCF]);
        }

        return input;
    }

    // The cells of the first sheet that still hold a formula, in ordinal order.
    private static string[] FormulaCells(string path) =>
        path.EndsWith(".xlsb", StringComparison.Ordinal)
            ? [.. XlsbTestFiles.Cells(path, XlsbTestFiles.SheetNames(path)[0])
                .Where(cell => cell.Value.Type is >= 8 and <= 11)
                .Select(cell => cell.Key)
                .Order(StringComparer.Ordinal)]
            : [.. Root(path, WorksheetUri(0))
                .Descendants(MainNamespace + "c")
                .Where(cell => cell.Element(MainNamespace + "f") is not null)
                .Select(cell => (string)cell.Attribute("r")!)
                .Order(StringComparer.Ordinal)];

    // B3 spills SEQUENCE into B4; .xlsb stores B4 as a formula cell that shares B3's array.
    private static string SpillCells(string fixture) =>
        fixture.EndsWith(".xlsb", StringComparison.Ordinal) ? "B3,B4" : "B3";

    private static string[] DefinedNameList(string path) =>
        path.EndsWith(".xlsb", StringComparison.Ordinal)
            ? XlsbTestFiles.DefinedNames(path)
            : [.. Root(path, WorkbookUri).Descendants(MainNamespace + "definedName").Select(name => (string)name.Attribute("name")!)];

    private static ExtractTestWorkbook MacroWorkbook() =>
        new ExtractTestWorkbook()
            .WorkbookXml(before: """<workbookPr codeName="ThisWorkbook"/>""")
            .Sheet("Keep", """<row r="1"><c r="A1"><f>Gone!A1</f><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Macros();

    private static string ContentType(string path, string uri)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return package.GetPart(new Uri(uri, UriKind.Relative)).ContentType;
    }

    private static byte[] PartBytes(string path, string uri)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        using Stream stream = package.GetPart(new Uri(uri, UriKind.Relative)).GetStream(FileMode.Open, FileAccess.Read);
        using MemoryStream copy = new();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static XElement Root(string path, string uri) => XDocument.Parse(ReadPart(path, uri)).Root!;

    private static XElement Cell(XElement worksheet, string reference) =>
        worksheet.Descendants(MainNamespace + "c").Single(cell => (string?)cell.Attribute("r") == reference);

    private Task<SheetExtractionFileResult> ExtractSingle(string input, params string[] sheets) =>
        ExtractSingle(input, keepVbaProject: false, sheets);

    private async Task<SheetExtractionFileResult> ExtractSingle(string input, bool keepVbaProject, params string[] sheets)
    {
        SheetExtractionBatchResult batch = await SheetExtractionEngine.ExtractAsync(
            new SheetExtractionRequest([input], keepVbaProject ? Path.Combine(outputDirectory, "kept") : outputDirectory, sheets)
            {
                KeepVbaProject = keepVbaProject,
            });
        return batch.Files.Single();
    }

    private async Task<SheetExtractionFileResult> AssertFailsWithoutOutput(
        string input,
        WorkbookFailureKind kind,
        string messagePart,
        params string[] sheets)
    {
        SheetExtractionFileResult result = await ExtractSingle(input, sheets);

        Assert.AreEqual(kind, result.FailureKind, result.ErrorMessage);
        StringAssert.Contains(result.ErrorMessage, messagePart);
        Assert.IsNull(result.Changes);
        Assert.IsNull(result.OutputPath);
        Assert.IsFalse(Directory.EnumerateFileSystemEntries(outputDirectory).Any());
        return result;
    }

    private sealed class InlineProgress(Action<WorkbookProgress> report) : IProgress<WorkbookProgress>
    {
        public void Report(WorkbookProgress value) => report(value);
    }
}
