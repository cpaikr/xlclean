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

    private static readonly Dictionary<string, CellArea> NoRanges = [];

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
                """<definedName name="Span">SUM(Keep:Keep2!$A$1)</definedName><definedName name="GoneRows">ROWS(GoneTable)</definedName>""" +
                """<definedName name="Spare">Keep2!$B$1</definedName>""")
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
            () => OpenXmlExtractVerifier.Verify(pivotSource, pivotOutput, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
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
        // Still reads only kept sheets, so only the comparison with the source can catch it.
        Edit(WorksheetUri(0), "Keep2!$A$1&gt;1", "Keep2!$A$1&gt;2");

        AssertRejected("Worksheet 'Keep' changed");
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

    [TestMethod]
    public void RejectsALostPartTheExtractionDoesNotRemove()
    {
        using (Package package = Package.Open(output, FileMode.Open, FileAccess.ReadWrite))
        {
            PackagePart workbook = package.GetPart(new Uri(WorkbookUri, UriKind.Relative));
            workbook.DeleteRelationship("rIdStyles");
            package.DeletePart(new Uri("/xl/styles.xml", UriKind.Relative));
        }

        AssertRejected("Part '/xl/styles.xml' was removed");
    }

    [TestMethod]
    public void RejectsALostRelationshipTheExtractionDoesNotRemove()
    {
        // An external target is no part, so only the relationship itself shows the loss.
        string linkSource = Path.Combine(testDirectory, "Link.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", string.Empty, """<hyperlinks><hyperlink ref="A1" r:id="rIdWeb" display="web"/></hyperlinks>""")
            .Sheet("Gone", string.Empty)
            .Save(linkSource);
        using (Package package = Package.Open(linkSource, FileMode.Open, FileAccess.ReadWrite))
        {
            package.GetPart(new Uri(WorksheetUri(0), UriKind.Relative)).CreateRelationship(
                new Uri("https://example.com/", UriKind.Absolute), TargetMode.External, RelationshipNamespace + "/hyperlink", "rIdWeb");
        }

        string linkOutput = ExtractCopy(linkSource, "LinkOutput.xlsx", "Keep");
        using (Package package = Package.Open(linkOutput, FileMode.Open, FileAccess.ReadWrite))
        {
            package.GetPart(new Uri(WorksheetUri(0), UriKind.Relative)).DeleteRelationship("rIdWeb");
        }

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(linkSource, linkOutput, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "lost 'rIdWeb'");
    }

    [TestMethod]
    public void RejectsARemovedNameThatReadsOnlyKeptSheets()
    {
        Edit(WorkbookUri, """<definedName name="Spare">Keep2!$B$1</definedName>""", string.Empty);

        AssertRejected("Defined name 'Spare' was removed, but it reads only what the output keeps");
    }

    [TestMethod]
    public void RejectsAKeptDataTableWhenOtherFormulasWereFrozen()
    {
        string tableSource = Path.Combine(testDirectory, "DataTable.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f>Gone!A1</f><v>5</v></c><c r="B1"><v>2</v></c></row>""" +
                """<row r="2"><c r="B2"><v>1</v></c><c r="C2"><f t="dataTable" ref="C2:C3" dt2D="0" dtr="0" r1="B1"/><v>5</v></c></row>""" +
                """<row r="3"><c r="B3"><v>2</v></c><c r="C3"><v>5</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>5</v></c></row>""")
            .Save(tableSource);
        string tableOutput = ExtractCopy(tableSource, "DataTableOutput.xlsx", "Keep");
        string sheet = ReadPart(tableOutput, WorksheetUri(0));
        Assert.Contains("""<c r="C2"><v>5</v></c>""", sheet);
        ReplacePart(tableOutput, WorksheetUri(0), sheet.Replace(
            """<c r="C2"><v>5</v></c>""",
            """<c r="C2"><f t="dataTable" ref="C2:C3" dt2D="0" dtr="0" r1="B1"/><v>5</v></c>""",
            StringComparison.Ordinal));

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(tableSource, tableOutput, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "keeps a data table, but other formulas were frozen");
    }

    [TestMethod]
    public void RejectsAKeptSpillReferenceAfterAnArrayAnchorFroze()
    {
        string spillSource = Path.Combine(testDirectory, "Spill.xlsx");
        new ExtractTestWorkbook()
            .Sheet(
                "Keep",
                """<row r="1"><c r="A1"><f t="array" ref="A1:A2">Gone!A1:A2</f><v>1</v></c><c r="E1"><f t="array" ref="E1:E2">_xlfn.SEQUENCE(2)</f><v>1</v></c>""" +
                """<c r="F1"><f>SUM(_xlfn.ANCHORARRAY(E1))</f><v>3</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="E2"><v>2</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>""")
            .Save(spillSource);
        string spillOutput = ExtractCopy(spillSource, "SpillOutput.xlsx", "Keep");
        string sheet = ReadPart(spillOutput, WorksheetUri(0));
        Assert.Contains("""<c r="F1"><v>3</v></c>""", sheet);
        ReplacePart(spillOutput, WorksheetUri(0), sheet.Replace(
            """<c r="F1"><v>3</v></c>""",
            """<c r="F1"><f>SUM(_xlfn.ANCHORARRAY(E1))</f><v>3</v></c>""",
            StringComparison.Ordinal));

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(spillSource, spillOutput, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "uses the spill operator");
    }

    [TestMethod]
    public void RejectsPivotCachesThatTradedPlaces()
    {
        string pivotSource = Path.Combine(testDirectory, "Pivots.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Sheet("Gone", string.Empty)
            .SheetPart("Keep", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable1.xml", PivotTable("First", 1), "rIdPivot1")
            .SheetPart("Keep", PivotTableRelationship, PivotTableContentType, "/xl/pivotTables/pivotTable2.xml", PivotTable("Second", 2), "rIdPivot2")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition1.xml", PivotCache("Keep"), "rIdCache1")
            .WorkbookPart(PivotCacheRelationship, PivotCacheContentType, "/xl/pivotCache/pivotCacheDefinition2.xml", PivotCache("Keep"), "rIdCache2")
            .WorkbookXml(afterNames: """<pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/><pivotCache cacheId="2" r:id="rIdCache2"/></pivotCaches>""")
            .Save(pivotSource);
        LinkPivotTables(pivotSource);
        string pivotOutput = ExtractCopy(pivotSource, "PivotsOutput.xlsx", "Keep");
        string workbook = ReadPart(pivotOutput, WorkbookUri);
        ReplacePart(pivotOutput, WorkbookUri, workbook
            .Replace("cacheId=\"1\"", "cacheId=\"x\"", StringComparison.Ordinal)
            .Replace("cacheId=\"2\"", "cacheId=\"1\"", StringComparison.Ordinal)
            .Replace("cacheId=\"x\"", "cacheId=\"2\"", StringComparison.Ordinal));

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(pivotSource, pivotOutput, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "Pivot table");
    }

    [TestMethod]
    public void VbaProjectMustBeGoneByDefault()
    {
        (string macroSource, string removed, string kept) = MacroOutputs();

        Assert.IsTrue(OpenXmlExtractVerifier.Verify(macroSource, removed, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None).RemovedVbaProject);

        // The kept output still has the project, which default mode must have removed.
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(macroSource, kept, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "VBA project was to be removed, but the workbook still relates to one");
    }

    [TestMethod]
    public void VbaSignatureLeftBehindIsRejected()
    {
        (string macroSource, string removed, _) = MacroOutputs();
        using (Package package = Package.Open(removed, FileMode.Open, FileAccess.ReadWrite))
        {
            PackagePart signature = package.CreatePart(new Uri(ProjectParts[1], UriKind.Relative), "application/vnd.ms-office.vbaProjectSignature");
            using Stream stream = signature.GetStream(FileMode.Create, FileAccess.Write);
            stream.Write("vbaProjectSignature"u8);
        }

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(macroSource, removed, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, ProjectParts[1]);
    }

    [TestMethod]
    public void VbaProjectMustBeKeptByteForByteOnRequest()
    {
        (string macroSource, string removed, string kept) = MacroOutputs();

        Assert.IsFalse(OpenXmlExtractVerifier.Verify(macroSource, kept, ["Keep"], NoRanges, keepVbaProject: true, CancellationToken.None).RemovedVbaProject);

        ExtractVerificationException missing = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(macroSource, removed, ["Keep"], NoRanges, keepVbaProject: true, CancellationToken.None));
        StringAssert.Contains(missing.Message, VbaProjectUri);

        using (Package package = Package.Open(kept, FileMode.Open, FileAccess.ReadWrite))
        {
            using Stream stream = package.GetPart(new Uri(VbaProjectUri, UriKind.Relative)).GetStream(FileMode.Create, FileAccess.Write);
            stream.Write("other payload"u8);
        }

        ExtractVerificationException changed = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(macroSource, kept, ["Keep"], NoRanges, keepVbaProject: true, CancellationToken.None));
        StringAssert.Contains(changed.Message, VbaProjectUri);
    }

    // A signed macro workbook, its default output, and its --keep-vba output.
    [TestMethod]
    public void UserFunctionCallKeptAfterTheProjectWentIsRejected()
    {
        string macroSource = Path.Combine(testDirectory, "Udf.xlsm");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><f>MyFunc(1)</f><v>3</v></c><c r="B1"><f>SUM(1)</f><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Macros()
            .Save(macroSource);
        string removed = ExtractCopy(macroSource, "Removed.xlsm", keepVbaProject: false, "Keep");
        string kept = ExtractCopy(macroSource, "Kept.xlsm", keepVbaProject: true, "Keep");

        Assert.IsTrue(OpenXmlExtractVerifier.Verify(macroSource, removed, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None).RemovedVbaProject);
        Assert.IsFalse(OpenXmlExtractVerifier.Verify(macroSource, kept, ["Keep"], NoRanges, keepVbaProject: true, CancellationToken.None).RemovedVbaProject);

        string sheet = ReadPart(removed, WorksheetUri(0));
        Assert.Contains("""<c r="A1"><v>3</v></c>""", sheet);
        ReplacePart(removed, WorksheetUri(0), sheet.Replace("""<c r="A1"><v>3</v></c>""", """<c r="A1"><f>MyFunc(1)</f><v>3</v></c>""", StringComparison.Ordinal));

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => OpenXmlExtractVerifier.Verify(macroSource, removed, ["Keep"], NoRanges, keepVbaProject: false, CancellationToken.None));
        StringAssert.Contains(exception.Message, "calls a function of the removed VBA project");
    }

    private (string Source, string Removed, string Kept) MacroOutputs()
    {
        string macroSource = Path.Combine(testDirectory, "Macro.xlsm");
        new ExtractTestWorkbook()
            .Sheet("Keep", """<row r="1"><c r="A1"><f>Gone!A1</f><v>1</v></c></row>""")
            .Sheet("Gone", """<row r="1"><c r="A1"><v>1</v></c></row>""")
            .Macros()
            .Save(macroSource);
        AddSignatures(macroSource);
        string removed = ExtractCopy(macroSource, "Removed.xlsm", keepVbaProject: false, "Keep");
        string kept = ExtractCopy(macroSource, "Kept.xlsm", keepVbaProject: true, "Keep");
        Assert.IsFalse(PartExists(removed, VbaProjectUri));
        Assert.IsTrue(PartExists(kept, VbaProjectUri));
        return (macroSource, removed, kept);
    }

    private string ExtractCopy(string input, string name, params string[] sheets) =>
        ExtractCopy(input, name, keepVbaProject: false, sheets);

    private string ExtractCopy(string input, string name, bool keepVbaProject, params string[] sheets)
    {
        SheetExtractionFileResult result = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([input], Path.Combine(testDirectory, Path.GetFileNameWithoutExtension(name)), sheets)
            {
                KeepVbaProject = keepVbaProject,
            })
            .GetAwaiter()
            .GetResult()
            .Files
            .Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        string copy = Path.Combine(testDirectory, name);
        File.Copy(result.OutputPath!, copy);
        return copy;
    }

    private void Verify() =>
        OpenXmlExtractVerifier.Verify(source, output, KeptSheets, NoRanges, keepVbaProject: false, CancellationToken.None);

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
