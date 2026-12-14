namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.Globalization;
using System.IO.Packaging;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.XlsbTestFiles;

/// <summary>
/// Extraction of .xlsb workbooks with a kept range (plans/extract-range.md), over the
/// Excel-saved ExtractRange and ExtractRangeContent fixtures, each saved by Excel as .xlsx too so
/// the two formats can be held to the same outcome.
/// </summary>
[TestClass]
public sealed class XlsbSheetExtractionRangeTests
{
    private const string Range = "ExtractRange";
    private const string Content = "ExtractRangeContent";

    private string testDirectory = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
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
        string input = Copy(Range + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other", "What", "Shared"], ("Data", "B2:F12"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        SheetExtractionChanges changes = result.Changes!;
        Assert.AreEqual("Data=B2:F12", string.Join(',', changes.KeptRanges.Select(range => $"{range.Sheet}={range.Range}")));
        Assert.AreEqual(43, changes.RemovedCells);
        Assert.AreEqual(21, changes.FrozenFormulas);

        // Outside, relative, whole-column, OFFSET, and print-area names go; the rest stay.
        Assert.AreEqual("InsideName,OtherName", string.Join(',', DefinedNames(result.OutputPath!).Where(name => !name.StartsWith("_xlfn.", StringComparison.Ordinal))));

        string output = result.OutputPath!;
        Dictionary<string, Biff12Record> cells = Cells(output, "Data");
        Assert.IsTrue(cells.Keys.All(reference => CellArea.Parse("B2:F12").Contains(CellArea.Parse(reference))), string.Join(',', cells.Keys));
        Assert.HasCount(55, cells);
        string[] kept = ["B3", "D3", "D4", "E4", "B5", "E5", "F5", "C6", "D6", "B10", "D11"];
        string[] frozen = ["C3", "E3", "F3", "B4", "C4", "F4", "C5", "D5", "B6", "E6", "F6", "B12", "F11"];
        Assert.IsTrue(kept.All(reference => XlsbFormulaCells.IsFormula(cells[reference].Type)), "kept");
        Assert.IsTrue(frozen.All(reference => !XlsbFormulaCells.IsFormula(cells[reference].Type)), "frozen");
        Assert.AreEqual(22.0, Number(cells["C3"]));

        List<Biff12Record> records = Records(output, SheetUri(output, "Data"));
        Biff12Record dimension = records.Single(record => record.Type == XlsbExtractRecords.SheetDimension);
        Assert.AreEqual("1,11,1,5", string.Join(',', Enumerable.Range(0, 4).Select(field => dimension.ReadUInt32(field * 4))));
        Biff12Record[] rows = [.. records.Where(record => record.Type == XlsbExtractRecords.RowHeader)];
        Assert.AreEqual("1,2,3,4,5,6,7,8,9,10,11", string.Join(',', rows.Select(row => row.ReadUInt32(0))));
        Assert.AreEqual("(1, 5)", string.Join(',', XlsbKeptRange.Spans(rows[0])), "The span A:G is cut to B:F.");

        // The limited sheet lost its binary index; Shared, read only by itself, kept its bytes and index.
        Assert.AreEqual(0, BinaryIndexes(output, "Data"));
        Assert.AreEqual(1, BinaryIndexes(output, "Shared"));
        Biff12Record calculation = Records(output, WorkbookUri).Single(record => record.Type == XlsbExtractRecords.CalcProp);
        Assert.AreEqual(0x0111, BinaryPrimitives.ReadUInt16LittleEndian(calculation.Data.AsSpan(24)) & 0x0111);
    }

    [TestMethod]
    public async Task SharedFormulasStayOnlyWhenTheirGroupLiesInsideAndReadsInside()
    {
        string input = Copy(Range + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, ["Shared"], ("Shared", "A2:H14"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(43, result.Changes!.FrozenFormulas);
        string output = result.OutputPath!;

        // C2:C11 reads A2:A11 and G3:G12 reads C3:C12, all inside. B1:B14 has its definition in
        // row 1, D2:D11 reads A1, E2:E11 reads $A$20, and F5:F16 crosses the bottom edge.
        string[] groups = [.. Records(output, SheetUri(output, "Shared"))
            .Where(record => record.Type == XlsbExtractRecords.SharedFormula)
            .Select(record => XlsbExtractRecords.Rectangle(record, 0).ToString())];
        Assert.AreEqual("C2:C11,G3:G12", string.Join(',', groups));
        Dictionary<string, Biff12Record> cells = Cells(output, "Shared");
        string[] kept = ["C2", "C11", "G3", "G12"];
        string[] frozen = ["B2", "D2", "E2", "F5", "F14"];
        Assert.IsTrue(kept.All(reference => XlsbFormulaCells.IsFormula(cells[reference].Type)), "kept");
        Assert.IsTrue(frozen.All(reference => !XlsbFormulaCells.IsFormula(cells[reference].Type)), "frozen");
    }

    [TestMethod]
    public async Task DeletingCellsAloneLeavesDataTables()
    {
        string input = Copy(Range + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, ["What"], ("What", "B2:G6"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(1, result.Changes!.RemovedCells);
        Assert.AreEqual(0, result.Changes.FrozenFormulas);
        Assert.AreEqual(2, Records(result.OutputPath!, SheetUri(result.OutputPath!, "What")).Count(record => record.Type == XlsbExtractRecords.DataTable));
    }

    [TestMethod]
    public async Task AOneInputDataTableIgnoresItsSecondInput()
    {
        // B3:C6 is a one-input table (fTable2 clear). Its unused second input is set to T20,
        // outside B2:G6, which [MS-XLSB] says readers must ignore.
        string input = Copy(Range + ".xlsb", testDirectory);
        Edit(input, SheetUri(input, "What"), records =>
        {
            int at = records.FindIndex(record => record.Type == XlsbExtractRecords.DataTable && (record.Data[32] & 0x02) == 0);
            byte[] data = (byte[])records[at].Data.Clone();
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(24), 19);
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(28), 19);
            records[at] = new Biff12Record(records[at].Type, data);
            return records;
        });

        SheetExtractionFileResult result = await Extract(input, ["What"], ("What", "B2:G6"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(0, result.Changes!.FrozenFormulas);
        Assert.AreEqual(2, Records(result.OutputPath!, SheetUri(result.OutputPath!, "What")).Count(record => record.Type == XlsbExtractRecords.DataTable));
    }

    [TestMethod]
    public async Task ADataTableWhoseHeaderRowIsOutsideFreezesEveryDataTable()
    {
        string input = Copy(Range + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, ["What"], ("What", "B3:G6"));

        // Both tables read row 2, and so do the formulas C3 and E3 at their corners.
        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(4, result.Changes!.FrozenFormulas);
        Assert.AreEqual(0, Records(result.OutputPath!, SheetUri(result.OutputPath!, "What")).Count(record => record.Type == XlsbExtractRecords.DataTable));
    }

    [TestMethod]
    public async Task ARangeWithoutCellsKeepsItsRowsWithoutSpansAndADimensionOfA1()
    {
        string input = Copy(Range + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", "H1:H5"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Assert.AreEqual(98, result.Changes!.RemovedCells);
        List<Biff12Record> records = Records(result.OutputPath!, SheetUri(result.OutputPath!, "Data"));
        Assert.IsFalse(records.Any(record => XlsbExtractRecords.IsCell(record.Type)));
        Assert.IsTrue(records.Single(record => record.Type == XlsbExtractRecords.SheetDimension).Data.All(value => value == 0));
        Biff12Record[] rows = [.. records.Where(record => record.Type == XlsbExtractRecords.RowHeader)];
        Assert.HasCount(5, rows);
        Assert.IsTrue(rows.All(row => XlsbKeptRange.Spans(row).Count == 0));
    }

    [TestMethod]
    [DataRow("C1:F12", "(5, 5)", DisplayName = "only the last cell left")]
    [DataRow("C1:E12", "", DisplayName = "no cell left")]
    public async Task AKeptRowThatLostCellsHasTheSpansOfTheCellsLeft(string area, string spans)
    {
        // Row 1 of Data keeps only A1 and F1, with the span A:F. Cut to the range, that span would
        // start or end where no cell is; BrtColSpan must start and end at a cell.
        string input = Copy(Range + ".xlsb", testDirectory);
        Edit(input, SheetUri(input, "Data"), records =>
        {
            List<Biff12Record> edited = [];
            uint row = uint.MaxValue;
            foreach (Biff12Record record in records)
            {
                row = record.Type == XlsbExtractRecords.RowHeader ? record.ReadUInt32(0) : row;
                if (row == 0 && record.Type == XlsbExtractRecords.RowHeader)
                {
                    edited.Add(XlsbKeptRange.WithSpans(record, [(0, 5)]));
                }
                else if (!(row == 0 && XlsbExtractRecords.IsCell(record.Type) && record.ReadUInt32(0) is not (0 or 5)))
                {
                    edited.Add(record);
                }
            }

            return edited;
        });

        SheetExtractionFileResult result = await Extract(input, ["Data", "Other"], ("Data", area));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        Biff12Record first = Records(result.OutputPath!, SheetUri(result.OutputPath!, "Data")).First(record => record.Type == XlsbExtractRecords.RowHeader);
        Assert.AreEqual(0u, first.ReadUInt32(0));
        Assert.AreEqual(spans, string.Join(',', XlsbKeptRange.Spans(first)));
    }

    [TestMethod]
    [DataRow("Merge", XlsbExtractRecords.MergeCell, 1, DisplayName = "merged cell")]
    [DataRow("Link", XlsbExtractRecords.HLink, 2, DisplayName = "hyperlink")]
    [DataRow("Cf", XlsbExtractRecords.BeginConditionalFormatting, 1, DisplayName = "conditional format")]
    [DataRow("Cf", XlsbExtractRecords.BeginConditionalFormatting14, 1, DisplayName = "Excel 2010 conditional format")]
    [DataRow("Dv", XlsbExtractRecords.DataValidation, 1, DisplayName = "validation")]
    [DataRow("Dv", XlsbExtractRecords.DataValidation14, 0, DisplayName = "Excel 2010 validation")]
    public async Task ItemsInsideStayAndItemsWhollyOutsideGoWithTheirUids(string sheet, int type, int count)
    {
        string input = Copy(Content + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, [sheet, "Other"], (sheet, "C3:F6"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        List<Biff12Record> records = Records(result.OutputPath!, SheetUri(result.OutputPath!, sheet));
        Assert.AreEqual(count, records.Count(record => record.Type == type));

        // Excel writes a uid before each hyperlink and validation and one for the sheet.
        int items = records.Count(record => record.Type is XlsbExtractRecords.HLink or XlsbExtractRecords.DataValidation or XlsbExtractRecords.DataValidation14);
        Assert.AreEqual(items + 1, records.Count(record => record.Type == XlsbExtractRecords.Uid));
        Biff12Record? list = records.Cast<Biff12Record?>().FirstOrDefault(record => record!.Value.Type is XlsbExtractRecords.BeginMergeCells or XlsbExtractRecords.BeginDataValidations);
        if (list is { } begin)
        {
            Assert.AreEqual(1u, begin.ReadUInt32(begin.Type == XlsbExtractRecords.BeginMergeCells ? 0 : 14));
        }
    }

    [TestMethod]
    public async Task ADroppedHyperlinkTakesItsRelationship()
    {
        string input = Copy(Content + ".xlsb", testDirectory);

        SheetExtractionFileResult result = await Extract(input, ["Link", "Other"], ("Link", "C3:F6"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        string sheetUri = SheetUri(result.OutputPath!, "Link");
        using Package package = Package.Open(result.OutputPath!, FileMode.Open, FileAccess.Read, FileShare.Read);
        string[] targets = [.. package.GetPart(new Uri(sheetUri, UriKind.Relative))
            .GetRelationships()
            .Select(relationship => relationship.TargetUri.OriginalString)];
        Assert.AreEqual("https://example.com/inside", string.Join(',', targets), "The binary index and the outside link go.");
    }

    [TestMethod]
    [DataRow("xlsx")]
    [DataRow("xlsb")]
    public async Task AHyperlinkToADeletedCellOfAKeptSheetHasItsOwnWarning(string format)
    {
        // Link!D4 leads to Other!A1: deleted when Other is limited to B2:H8, gone with Other when
        // only Link is kept.
        string input = Copy($"{Content}.{format}", testDirectory);

        SheetExtractionFileResult limited = await Extract(input, ["Link", "Other"], "limited", [("Link", "C3:F6"), ("Other", "B2:H8")]);
        SheetExtractionFileResult removed = await Extract(input, ["Link"], "removed", [("Link", "C3:F6")]);

        Assert.AreEqual(WorkbookFailureKind.None, limited.FailureKind, limited.ErrorMessage);
        Assert.AreEqual(WorkbookFailureKind.None, removed.FailureKind, removed.ErrorMessage);
        StringAssert.StartsWith(
            limited.Warnings.Single(warning => warning.Contains("hyperlinks", StringComparison.Ordinal)),
            $"1 hyperlinks {SheetExtractionEngine.HyperlinkOutsideRangeWarningPhrase}");
        StringAssert.StartsWith(
            removed.Warnings.Single(warning => warning.Contains("hyperlinks", StringComparison.Ordinal)),
            $"1 hyperlinks {SheetExtractionEngine.HyperlinkWarningPhrase}");
    }

    [TestMethod]
    [DataRow(1u, 2u, true, "C1:F6", "", DisplayName = "page fields inside")]
    [DataRow(1u, 2u, true, "C2:F6", "pivot table at C1:D6", DisplayName = "page fields outside")]
    [DataRow(0u, 0u, false, "C1:F6", "", DisplayName = "classic layout, page row inside")]
    [DataRow(0u, 0u, false, "C3:F6", "pivot table at C1:D6", DisplayName = "classic layout, page row outside")]
    public async Task APivotTablesPageAreaMustBeInsideTheRange(uint pageRows, uint pageColumns, bool newDropZones, string area, string failure)
    {
        // Pivot's body is C3:D6. One page row of two page columns is C1:D1; ccolPage counts
        // columns, not fields. In the classic layout (fNewDropZones clear) a pivot table without
        // page fields has its page row two rows above the body, C1:D1 too.
        string input = Copy(Content + ".xlsb", testDirectory);
        Edit(input, "/xl/pivotTables/pivotTable1.bin", records =>
        {
            int location = records.FindIndex(record => record.Type == XlsbExtractRecords.BeginPivotLocation);
            byte[] data = (byte[])records[location].Data.Clone();
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(28), pageRows);
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(32), pageColumns);
            records[location] = new Biff12Record(records[location].Type, data);

            int view = records.FindIndex(record => record.Type == XlsbExtractRecords.BeginSXView);
            data = (byte[])records[view].Data.Clone();
            data[8] = (byte)(newDropZones ? data[8] | 0x10 : data[8] & ~0x10);
            records[view] = new Biff12Record(records[view].Type, data);
            return records;
        });

        SheetExtractionFileResult result = await Extract(input, ["Pivot", "Other"], ("Pivot", area));

        if (failure.Length == 0)
        {
            Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        }
        else
        {
            Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, result.FailureKind, result.ErrorMessage);
            StringAssert.Contains(result.ErrorMessage, failure);
            Assert.IsNull(result.OutputPath);
        }
    }

    [TestMethod]
    [DataRow(Range, "Data,Other,What,Shared", "Data!B2:F12", "", false, DisplayName = "Data, stored differently")]
    [DataRow(Range, "Data,Other", "Data!A:C", "", false, DisplayName = "whole columns, stored differently")]
    [DataRow(Range, "Data", "Data!H1:H5", "", true, DisplayName = "no cell left")]
    [DataRow(Range, "Shared", "Shared!A2:H14", "", true, DisplayName = "shared formulas")]
    [DataRow(Range, "What", "What!B2:G6", "", true, DisplayName = "data tables inside")]
    [DataRow(Range, "What", "What!B3:G6", "", true, DisplayName = "data tables reading row 2")]
    [DataRow(Content, "Merge,Other", "Merge!C3:F6", "", true, DisplayName = "merged cells")]
    [DataRow(Content, "Merge,Other", "Merge!D4:F8", "merged cell at 'C3:D4' that crosses", true, DisplayName = "merged cell crossing")]
    [DataRow(Content, "Link,Other", "Link!C3:F6", "", true, DisplayName = "hyperlinks")]
    [DataRow(Content, "Link,Other", "Link!D4:F8", "", true, DisplayName = "hyperlinks partly outside")]
    [DataRow(Content, "Cf,Other", "Cf!C3:F6", "", true, DisplayName = "conditional formats")]
    [DataRow(Content, "Cf,Other", "Cf!D4:F8", "conditional format at 'C3:D4' that crosses", true, DisplayName = "conditional format crossing")]
    [DataRow(Content, "Dv,Other", "Dv!C3:F6", "", true, DisplayName = "validations")]
    [DataRow(Content, "Dv,Other", "Dv!D4:F8", "data validation at 'C3:D4' that crosses", true, DisplayName = "validation crossing")]
    [DataRow(Content, "Table,Other", "Table!C3:F6", "", true, DisplayName = "table")]
    [DataRow(Content, "Table,Other", "Table!D4:F8", "table at C3:D4", true, DisplayName = "table crossing")]
    [DataRow(Content, "Filter,Other", "Filter!C3:F6", "", true, DisplayName = "auto filter")]
    [DataRow(Content, "Filter,Other", "Filter!D4:F8", "auto filter at C3:D4", true, DisplayName = "auto filter crossing")]
    [DataRow(Content, "Note,Other", "Note!C3:F6", "", true, DisplayName = "comment")]
    [DataRow(Content, "Note,Other", "Note!D4:F8", "comment at C3:C3", true, DisplayName = "comment outside")]
    [DataRow(Content, "Chart,Other", "Chart!C3:F6", "", true, DisplayName = "chart")]
    [DataRow(Content, "Chart,Other", "Chart!D4:F8", "drawing object at C3:E5", true, DisplayName = "chart crossing")]
    [DataRow(Content, "Spark,Other", "Spark!C3:F6", "", true, DisplayName = "sparkline")]
    [DataRow(Content, "Spark,Other", "Spark!D4:F8", "sparkline at C3:C3", true, DisplayName = "sparkline outside")]
    [DataRow(Content, "Pivot,Other", "Pivot!C3:F6", "", true, DisplayName = "pivot table")]
    [DataRow(Content, "Pivot,Other", "Pivot!D4:F8", "pivot table at C3:D6", true, DisplayName = "pivot table crossing")]
    [DataRow(Content, "Pivot,Other", "Other!A1:H8", "cell outside a kept range", true, DisplayName = "pivot cache reading outside")]
    public async Task BinaryAndOpenXmlWorkbooksHaveTheSameOutcome(string fixture, string sheets, string range, string failure, bool sameFrozen)
    {
        int split = range.LastIndexOf('!');
        (string Sheet, string Area) kept = (range[..split], range[(split + 1)..]);
        SheetExtractionFileResult openXml = await Extract(Copy(fixture + ".xlsx", testDirectory), sheets.Split(','), kept, "xlsx");
        SheetExtractionFileResult binary = await Extract(Copy(fixture + ".xlsb", testDirectory), sheets.Split(','), kept, "xlsb");

        if (failure.Length > 0)
        {
            Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, binary.FailureKind, binary.ErrorMessage);
            StringAssert.Contains(binary.ErrorMessage, failure);
            Assert.AreEqual(openXml.ErrorMessage, binary.ErrorMessage);
            Assert.IsNull(binary.OutputPath);
            return;
        }

        Assert.AreEqual(WorkbookFailureKind.None, openXml.FailureKind, openXml.ErrorMessage);
        Assert.AreEqual(WorkbookFailureKind.None, binary.FailureKind, binary.ErrorMessage);
        Assert.AreEqual(openXml.Changes!.RemovedCells, binary.Changes!.RemovedCells);
        Assert.AreEqual(openXml.Changes.RemovedDefinedNames, binary.Changes.RemovedDefinedNames);
        Assert.AreEqual(string.Join(',', openXml.Changes.KeptRanges), string.Join(',', binary.Changes.KeptRanges));

        // Excel shares a formula over three to five cells in .xlsx but writes it cell by cell in
        // .xlsb, and an .xlsb array's other cells are formula records; there the counts differ.
        if (sameFrozen)
        {
            Assert.AreEqual(openXml.Changes.FrozenFormulas, binary.Changes.FrozenFormulas);
        }
    }

    [TestMethod]
    [DataRow("Watch", "605", DisplayName = "cell watch")]
    [DataRow("Scenario", "500", DisplayName = "scenario")]
    public async Task CellWatchesAndScenariosFailAsBefore(string sheet, string type)
    {
        // This tool does not read these records on any sheet, so they fail with a range or without.
        SheetExtractionFileResult limited = await Extract(Copy(Content + ".xlsb", testDirectory), [sheet], (sheet, "C3:F6"));
        SheetExtractionFileResult whole = await Extract(Copy(Content + ".xlsb", testDirectory, "Whole.xlsb"), [sheet]);

        foreach (SheetExtractionFileResult result in new[] { limited, whole })
        {
            Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, result.FailureKind, result.ErrorMessage);
            StringAssert.Contains(result.ErrorMessage, $"binary record type {type}");
            Assert.IsNull(result.OutputPath);
        }
    }

    [TestMethod]
    [DataRow(true, DisplayName = "around the cells")]
    [DataRow(false, DisplayName = "among the cells")]
    public async Task AKnownRecordALimitedSheetCannotPlaceFailsOnlyThere(bool aroundTheCells)
    {
        // Differential formats (BrtBeginDXFs) at the top level of a sheet, or a row's descent
        // outside its BrtACBegin group: known and formula-free, but not placed by the range.
        string input = Copy(Range + ".xlsb", testDirectory);
        Edit(input, SheetUri(input, "Data"), records =>
        {
            int at = aroundTheCells
                ? records.FindIndex(record => record.Type == XlsbExtractRecords.EndSheetData) + 1
                : records.FindIndex(record => record.Type == XlsbExtractRecords.RowHeader) + 1;
            records.InsertRange(at, aroundTheCells ? [new Biff12Record(505, [0, 0, 0, 0]), new Biff12Record(506, [])] : [new Biff12Record(XlsbExtractRecords.RowDescent, [6, 0])]);
            return records;
        });
        string whole = Path.Combine(testDirectory, "Whole.xlsb");
        File.Copy(input, whole);

        SheetExtractionFileResult limited = await Extract(input, ["Data", "Other"], ("Data", "B2:F12"));
        SheetExtractionFileResult unlimited = await Extract(whole, ["Data", "Other"]);

        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, limited.FailureKind, limited.ErrorMessage);
        StringAssert.Contains(limited.ErrorMessage, "cannot place within its kept range");
        Assert.IsNull(limited.OutputPath);
        Assert.AreEqual(WorkbookFailureKind.None, unlimited.FailureKind, unlimited.ErrorMessage);
    }

    [TestMethod]
    public async Task ATableColumnFormulaThatReadsALimitedSheetRelativelyGoesEvenWhenTheRangeCoversTheSheet()
    {
        // A column formula applies down the whole column, so its relative coordinates into a
        // limited sheet have no known cell. CalcTable's third formula reads Calc relatively and
        // goes although the range keeps every cell of Calc; the other two read only Data!$A$1 or
        // the table.
        string[] sheets = ["Data", "Summary", "Calc", "Middle", "Last"];
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string table = Workbook(input, workbook => workbook.Tables.Single(candidate => candidate.DisplayName == "CalcTable").Part.Uri.OriginalString);
        int before = Records(input, table).Count(record => record.Type == XlsbExtractRecords.ListCalculatedColumnFormula);

        SheetExtractionFileResult whole = await Extract(input, sheets);
        SheetExtractionFileResult limited = await Extract(input, sheets, ("Calc", "A1:XFD1048576"));

        Assert.AreEqual(WorkbookFailureKind.None, whole.FailureKind, whole.ErrorMessage);
        Assert.AreEqual(WorkbookFailureKind.None, limited.FailureKind, limited.ErrorMessage);
        Assert.AreEqual(0, whole.Changes!.RemovedTableFormulaDefinitions);
        Assert.AreEqual(0, limited.Changes!.RemovedCells);
        Assert.AreEqual(3, before);
        Assert.AreEqual(1, limited.Changes.RemovedTableFormulaDefinitions);
        Assert.AreEqual(2, Records(limited.OutputPath!, table).Count(record => record.Type == XlsbExtractRecords.ListCalculatedColumnFormula));
    }

    [TestMethod]
    public async Task ANameWithAnUnqualifiedReferenceGoesWhileASheetIsLimited()
    {
        // Excel writes a name's references as PtgRef3d or PtgArea3d. A PtgArea without a sheet
        // means the sheet the name is used on, like a bare '!' reference in .xlsx, so it may read
        // any limited sheet's outside even when its cells are inside the range there.
        string input = Copy(Range + ".xlsb", testDirectory);
        Edit(input, WorkbookUri, records =>
        {
            int index = records.FindIndex(record =>
                record.Type == XlsbExtractRecords.Name && XlsbExtractWorkbook.ReadName(record, 0).Name == "InsideName");
            XlsbFormulaSpan formula = XlsbExtractWorkbook.ReadName(records[index], index).Formula;
            byte[] data = records[index].Data;

            // PtgArea (0x25): rwFirst, rwLast (4 each), colFirst, colLast (2 each), all absolute: C3:D4.
            byte[] rgce = [0x25, 2, 0, 0, 0, 3, 0, 0, 0, 2, 0, 3, 0];
            using MemoryStream rebuilt = new();
            rebuilt.Write(data, 0, formula.RgceOffset - 4);
            rebuilt.Write(BitConverter.GetBytes(rgce.Length));
            rebuilt.Write(rgce);
            rebuilt.Write(BitConverter.GetBytes(0));
            rebuilt.Write(data, formula.End, data.Length - formula.End);
            records[index] = new Biff12Record(XlsbExtractRecords.Name, rebuilt.ToArray());
            return records;
        });

        SheetExtractionFileResult whole = await Extract(input, ["Data", "Other"]);
        SheetExtractionFileResult limited = await Extract(input, ["Data", "Other"], ("Data", "B2:F12"));

        Assert.AreEqual(WorkbookFailureKind.None, whole.FailureKind, whole.ErrorMessage);
        Assert.AreEqual(WorkbookFailureKind.None, limited.FailureKind, limited.ErrorMessage);
        CollectionAssert.Contains(DefinedNames(whole.OutputPath!), "InsideName");
        CollectionAssert.DoesNotContain(DefinedNames(limited.OutputPath!), "InsideName");
        CollectionAssert.Contains(DefinedNames(limited.OutputPath!), "OtherName");
    }

    [TestMethod]
    public async Task AFunctionReachingPastItsArgumentsFreezesItsCellAndDeletesItsNameWhileASheetIsLimited()
    {
        // B3 and InsideName read only cells inside B2:F12. B3 gains "+SUMIF(0,0,0)" through
        // PtgFuncVar and InsideName "+ACTIVE.CELL()" through PtgFunc: SUMIF resizes its sum range
        // and ACTIVE.CELL reads whatever cell is active, so either may read a deleted cell.
        string input = Copy(Range + ".xlsb", testDirectory);
        Edit(input, SheetUri(input, "Data"), records =>
        {
            int index = CellIndex(records, "B3");
            Assert.IsNull(Tokens(records[index]).SharedRow, "B3 holds its own formula.");
            records[index] = AppendTokens(records[index], XlsbFormulaCells.FormulaOffset(records[index]), [0x1E, 0, 0, 0x1E, 0, 0, 0x1E, 0, 0, 0x42, 3, 0x59, 0x01, 0x03]);
            return records;
        });
        Edit(input, WorkbookUri, records =>
        {
            int index = records.FindIndex(record =>
                record.Type == XlsbExtractRecords.Name && XlsbExtractWorkbook.ReadName(record, 0).Name == "InsideName");
            XlsbFormulaSpan formula = XlsbExtractWorkbook.ReadName(records[index], index).Formula;
            records[index] = AppendTokens(records[index], formula.RgceOffset - 4, [0x41, 0x5E, 0x00, 0x03]);
            return records;
        });

        SheetExtractionFileResult whole = await Extract(input, ["Data", "Other"]);
        SheetExtractionFileResult limited = await Extract(input, ["Data", "Other"], ("Data", "B2:F12"));

        Assert.AreEqual(WorkbookFailureKind.None, whole.FailureKind, whole.ErrorMessage);
        Assert.AreEqual(WorkbookFailureKind.None, limited.FailureKind, limited.ErrorMessage);
        Assert.IsTrue(XlsbFormulaCells.IsFormula(Cells(whole.OutputPath!, "Data")["B3"].Type), "Without a range nothing changes.");
        CollectionAssert.Contains(DefinedNames(whole.OutputPath!), "InsideName");
        Assert.IsFalse(XlsbFormulaCells.IsFormula(Cells(limited.OutputPath!, "Data")["B3"].Type));
        CollectionAssert.DoesNotContain(DefinedNames(limited.OutputPath!), "InsideName");
    }

    [TestMethod]
    public async Task AValidationGoesWithTheListBeforeIt()
    {
        // [MS-XLSB] DVALS puts a list's BrtDValList in a BrtACBegin group before the BrtDVal whose
        // formula it replaces. Excel 16 does not write one, so each validation of Dv gains one:
        // the one at C3:D4 stays with its list, and the one at A7:B8 goes with its list.
        string input = Copy(Content + ".xlsb", testDirectory);
        Edit(input, SheetUri(input, "Dv"), records =>
        {
            Biff12Record begin = records.First(record => record.Type == XlsbExtractRecords.AlternateContentBegin);
            Biff12Record end = records.First(record => record.Type == XlsbExtractRecords.AlternateContentEnd);

            // strDvalList, an XLWideString: "a", quoted.
            Biff12Record list = new(XlsbExtractRecords.DataValidationList, [3, 0, 0, 0, (byte)'"', 0, (byte)'a', 0, (byte)'"', 0]);
            for (int at = records.Count - 1; at >= 0; at--)
            {
                if (records[at].Type == XlsbExtractRecords.DataValidation)
                {
                    records.InsertRange(at, [begin, list, end]);
                }
            }

            return records;
        });
        Assert.AreEqual(2, Records(input, SheetUri(input, "Dv")).Count(record => record.Type == XlsbExtractRecords.DataValidationList));

        SheetExtractionFileResult result = await Extract(input, ["Dv", "Other"], ("Dv", "C3:F6"));

        Assert.AreEqual(WorkbookFailureKind.None, result.FailureKind, result.ErrorMessage);
        List<Biff12Record> records = Records(result.OutputPath!, SheetUri(result.OutputPath!, "Dv"));
        Assert.AreEqual(1, records.Count(record => record.Type == XlsbExtractRecords.DataValidation));
        Assert.AreEqual(1, records.Count(record => record.Type == XlsbExtractRecords.DataValidationList));
        int validation = records.FindIndex(record => record.Type == XlsbExtractRecords.DataValidation);
        Assert.AreEqual(XlsbExtractRecords.DataValidationList, records[validation - 2].Type);
    }

    [TestMethod]
    public async Task AHyperlinkInsideAnAutoFilterGroupFails()
    {
        // The worksheet grammar puts hyperlinks outside the auto filter, whose placement reads only
        // filter and sort records; one inside it would escape its own placement.
        string input = Copy(Content + ".xlsb", testDirectory);
        Biff12Record hyperlink = Records(input, SheetUri(input, "Link")).First(record => record.Type == XlsbExtractRecords.HLink);
        Edit(input, SheetUri(input, "Filter"), records =>
        {
            records.Insert(records.FindIndex(record => record.Type == XlsbExtractRecords.EndAutoFilter), hyperlink);
            return records;
        });

        SheetExtractionFileResult result = await Extract(input, ["Filter", "Other"], ("Filter", "C3:F6"));

        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, result.FailureKind, result.ErrorMessage);
        StringAssert.Contains(result.ErrorMessage, $"binary record type {XlsbExtractRecords.HLink}, which this tool cannot place");
        Assert.IsNull(result.OutputPath);
    }

    [TestMethod]
    public async Task AnUnknownRecordFailsALimitedSheet()
    {
        string input = Copy(Range + ".xlsb", testDirectory);
        Edit(input, SheetUri(input, "Data"), records =>
        {
            records.Insert(records.FindIndex(record => record.Type == XlsbExtractRecords.EndSheetData) + 1, new Biff12Record(4000, [1, 2]));
            return records;
        });

        SheetExtractionFileResult result = await Extract(input, ["Data"], ("Data", "B2:F12"));

        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, result.FailureKind, result.ErrorMessage);
        StringAssert.Contains(result.ErrorMessage, "4000");
        Assert.IsNull(result.OutputPath);
    }

    // Appends tokens to the formula whose cce field is at formulaOffset, keeping its extra data.
    private static Biff12Record AppendTokens(Biff12Record record, int formulaOffset, byte[] tokens)
    {
        XlsbFormulaSpan formula = XlsbFormulaSpan.Read(record, formulaOffset);
        byte[] data = record.Data;
        using MemoryStream rebuilt = new();
        rebuilt.Write(data, 0, formulaOffset);
        rebuilt.Write(BitConverter.GetBytes(formula.RgceLength + tokens.Length));
        rebuilt.Write(data, formula.RgceOffset, formula.RgceLength);
        rebuilt.Write(tokens);
        rebuilt.Write(data, formula.RgceOffset + formula.RgceLength, data.Length - formula.RgceOffset - formula.RgceLength);
        return new Biff12Record(record.Type, rebuilt.ToArray());
    }

    private static int BinaryIndexes(string path, string sheet)
    {
        string sheetUri = SheetUri(path, sheet);
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return package.GetPart(new Uri(sheetUri, UriKind.Relative)).GetRelationshipsByType(XlsbSheetExtractor.BinaryIndexRelationship).Count();
    }

    private Task<SheetExtractionFileResult> Extract(string input, string[] sheets, (string Sheet, string Area) range, string folder = "out") =>
        Extract(input, sheets, folder, [range]);

    private Task<SheetExtractionFileResult> Extract(string input, string[] sheets) => Extract(input, sheets, "whole", []);

    private async Task<SheetExtractionFileResult> Extract(string input, string[] sheets, string folder, (string Sheet, string Area)[] ranges)
    {
        SheetExtractionBatchResult batch = await SheetExtractionEngine.ExtractAsync(
            new SheetExtractionRequest([input], Path.Combine(testDirectory, folder, Path.GetFileNameWithoutExtension(input)), sheets)
            {
                KeptRanges = ranges.ToDictionary(range => range.Sheet, range => CellArea.Parse(range.Area), StringComparer.OrdinalIgnoreCase),
            });
        return batch.Files.Single();
    }
}
