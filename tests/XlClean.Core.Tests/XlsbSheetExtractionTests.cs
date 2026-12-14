namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.Globalization;
using System.Security.Cryptography;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.XlsbTestFiles;

/// <summary>
/// Sheet extraction of Excel-saved .xlsb fixtures (see Fixtures/README.md). ExtractMain's
/// Summary reads Data, Calc, Middle, and Last in every way the token walker knows.
/// </summary>
[TestClass]
public sealed class XlsbSheetExtractionTests
{
    // ExtractFormulas without Gone1, Mid (between K and K2), and Gone2.
    private static readonly string[] FormulaSheets = ["K", "K2", "S"];
    private static readonly string[] SharedAnchors = ["B1", "C1"];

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
    public async Task KeepsNamedSheetsFreezesWhatTheyReadAndRenumbersNames()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        byte[] sourceHash = SHA256.HashData(await File.ReadAllBytesAsync(input));

        SheetExtractionFileResult result = await ExtractSingle(input, "summary", "Calc");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        CollectionAssert.AreEqual(sourceHash, SHA256.HashData(await File.ReadAllBytesAsync(input)));
        Assert.AreEqual("ExtractMain_시트추출.xlsb", Path.GetFileName(result.OutputPath));
        SheetExtractionChanges changes = result.Changes!;
        Assert.AreEqual("Summary,Calc", string.Join(",", changes.KeptSheets));
        Assert.AreEqual("Data,Middle,Last", string.Join(",", changes.RemovedSheets));

        // Summary: 14 cells of column A, C1:C5, D1:D2, G1:G2, I1:I12; Calc: two table cells and the data table.
        Assert.AreEqual(38, changes.FrozenFormulas);
        Assert.AreEqual(3, changes.RemovedDefinedNames);
        Assert.AreEqual(0, changes.RemovedExternalLinks);
        Assert.AreEqual(SheetExtractionEngine.IndirectWarning(15) + "|" + SheetExtractionEngine.HyperlinkWarning(1), string.Join("|", result.Warnings));

        string output = result.OutputPath!;
        Assert.AreEqual("Summary,Calc", string.Join(",", SheetNames(output)));
        Assert.AreEqual(
            "_xlfn._xlws.FILTER,_xlfn.SEQUENCE,_xlfn.SHEETS,_xlfn.SINGLE,_xlfn.XLOOKUP,BName_Kept,IndirectName,Calc!LocalOnCalc,ZName_Later",
            string.Join(",", DefinedNames(output)));

        Dictionary<string, Biff12Record> summary = Cells(output, "Summary");
        Assert.AreEqual(XlsbFormulaCells.CellReal, summary["A1"].Type);
        Assert.AreEqual(2.0, Number(summary["A1"]));
        Assert.AreEqual(XlsbFormulaCells.FormulaNumber, summary["A2"].Type);
        Assert.AreEqual(XlsbFormulaCells.CellString, summary["A18"].Type);
        Assert.AreEqual(XlsbFormulaCells.CellBoolean, summary["A19"].Type);
        Assert.AreEqual(XlsbFormulaCells.CellError, summary["A20"].Type);

        // =ZName_Later*2 and =Calc!LocalOnCalc+BName_Kept point at the renumbered names.
        Assert.AreEqual("ZName_Later", string.Join(",", NamesUsed(output, summary["A7"])));
        Assert.AreEqual("LocalOnCalc,BName_Kept", string.Join(",", NamesUsed(output, summary["A9"])));
        Assert.AreEqual("_xlfn.XLOOKUP", string.Join(",", NamesUsed(output, summary["A16"])));
    }

    [TestMethod]
    public async Task OutputDropsRemovedPartsIndexesCalculationChainAndSheetTitles()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        string output = result.OutputPath!;
        foreach (string part in new[]
        {
            "/xl/worksheets/sheet1.bin", "/xl/worksheets/sheet4.bin", "/xl/worksheets/sheet5.bin", "/xl/calcChain.bin",
            "/xl/worksheets/binaryIndex2.bin", "/xl/worksheets/binaryIndex3.bin", "/xl/pivotTables/pivotTable1.bin",
            "/xl/pivotCache/pivotCacheDefinition2.bin", "/xl/pivotCache/pivotCacheRecords2.bin",
        })
        {
            Assert.IsFalse(PartExists(output, part), part);
        }

        Assert.IsTrue(PartExists(output, "/xl/pivotTables/pivotTable2.bin"));
        Assert.IsTrue(PartExists(output, "/xl/pivotCache/pivotCacheDefinition1.bin"));
        Assert.IsTrue(PartExists(output, "/xl/drawings/drawing1.xml"));
        Assert.DoesNotContain("TitlesOfParts", ExtractTestWorkbook.ReadPart(output, "/docProps/app.xml"));

        // The kept pivot table's cache id stays; the removed one's goes.
        uint[] cacheIds = [.. Records(output, WorkbookUri)
            .Where(record => record.Type == XlsbExtractRecords.BeginPivotCacheId)
            .Select(record => record.ReadUInt32(0))];
        Assert.HasCount(1, cacheIds);

        Biff12Record calculation = Records(output, WorkbookUri).Single(record => record.Type == XlsbExtractRecords.CalcProp);
        Assert.AreEqual(0u, calculation.ReadUInt32(0));
        Assert.AreEqual(0x0111, BinaryPrimitives.ReadUInt16LittleEndian(calculation.Data.AsSpan(24)) & 0x0111);
    }

    [TestMethod]
    public async Task ExternSheetKeepsItsEntriesWithNewPositions()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        // Source: Summary, Calc, Data, Data:Calc, Summary:Calc, Calc:Last, the workbook, Middle.
        Assert.AreEqual(
            "(0,0,0) (0,1,1) (0,-1,-1) (0,-1,-1) (0,0,1) (0,-1,-1) (0,-2,-2) (0,-1,-1)",
            Xtis(result.OutputPath!));
    }

    [TestMethod]
    public async Task ThreeDimensionalSpanThatLosesAMiddleSheetIsFrozen()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        // Both ends of SUM(Calc:Last!A1) stay; Middle between them goes.
        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc", "Last");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Dictionary<string, Biff12Record> summary = Cells(result.OutputPath!, "Summary");
        Assert.AreEqual(XlsbFormulaCells.CellReal, summary["A5"].Type);
        Assert.AreEqual(XlsbFormulaCells.FormulaNumber, summary["A4"].Type);
    }

    [TestMethod]
    public async Task SharedAndArrayRangesFreezeOrStayWhole()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        string output = result.OutputPath!;
        List<Biff12Record> records = Records(output, SheetUri(output, "Summary"));
        (uint, uint)[] ranges = [.. records
            .Where(record => record.Type is XlsbExtractRecords.SharedFormula or XlsbExtractRecords.ArrayFormula)
            .Select(record => XlsbExtractRecords.RangeBox(record))
            .Select(box => (box.FirstRow, box.FirstColumn))];

        // Kept: E1:E2 (Calc), F1:F3 (SEQUENCE), M2:M12 (=L*2). Frozen: D1:D2 and G1:G2 (Data), I2:I12 (INDIRECT).
        Assert.AreEqual("(0, 4),(0, 5),(1, 12)", string.Join(",", ranges));
        Dictionary<string, Biff12Record> summary = Cells(output, "Summary");
        foreach (string frozen in new[] { "D1", "D2", "G1", "G2", "I1", "I2", "I12" })
        {
            Assert.AreEqual(XlsbFormulaCells.CellReal, summary[frozen].Type, frozen);
        }

        foreach (string kept in new[] { "E1", "E2", "F1", "F3", "M2", "M12" })
        {
            Assert.AreEqual(XlsbFormulaCells.FormulaNumber, summary[kept].Type, kept);
        }

        // Cell metadata marks dynamic arrays: F1 keeps its record, frozen G1 loses its own.
        Assert.AreEqual(1, records.Count(record => record.Type == XlsbExtractRecords.CellMeta));
        Assert.AreEqual(XlsbExtractRecords.CellMeta, records[CellIndex(records, "F1") - 1].Type);
    }

    [TestMethod]
    public async Task DataTableIsFrozenWhenAnyFormulaIsAndTableFormulasThatReadRemovedSheetsGo()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        string output = result.OutputPath!;
        Assert.IsFalse(Records(output, SheetUri(output, "Calc")).Any(record => record.Type == XlsbExtractRecords.DataTable));
        string table = Workbook(output, workbook => workbook.Tables.Single(candidate => candidate.DisplayName == "CalcTable").Part.Uri.OriginalString);
        Assert.AreEqual(2, Records(output, table).Count(record => record.Type == XlsbExtractRecords.ListCalculatedColumnFormula));
        Dictionary<string, Biff12Record> calc = Cells(output, "Calc");
        Assert.AreEqual(XlsbFormulaCells.FormulaNumber, calc["I2"].Type);
        Assert.AreEqual(XlsbFormulaCells.CellReal, calc["J2"].Type);
    }

    [TestMethod]
    public async Task KeepingEverySheetFreezesOnlyIndirectAndTheDataTable()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Data", "Summary", "Calc", "Middle", "Last");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(16, result.Changes!.FrozenFormulas);
        Assert.AreEqual(0, result.Changes.RemovedDefinedNames);
        Assert.AreEqual(SheetExtractionEngine.IndirectWarning(15), result.Warnings.Single());
    }

    [TestMethod]
    public async Task LinksToOtherWorkbooksAreRemovedAndTheirFormulasFrozen()
    {
        string input = Copy("ExtractExternal.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(2, result.Changes!.FrozenFormulas);
        Assert.AreEqual(1, result.Changes.RemovedDefinedNames);
        Assert.AreEqual(1, result.Changes.RemovedExternalLinks);
        string output = result.OutputPath!;
        Assert.IsFalse(PartExists(output, "/xl/externalLinks/externalLink1.bin"));
        Assert.AreEqual("KeptName", string.Join(",", DefinedNames(output)));
        Assert.IsTrue(Workbook(output, workbook => workbook.SupportingLinks.All(link => link.Kind == XlsbSupportingLinkKind.Self)));
        Assert.AreEqual("(0,-1,-1) (0,-1,-1) (0,0,0)", Xtis(output));
        Dictionary<string, Biff12Record> keep = Cells(output, "Keep");
        Assert.AreEqual(XlsbFormulaCells.CellReal, keep["A1"].Type);
        Assert.AreEqual(XlsbFormulaCells.CellReal, keep["A2"].Type);
        Assert.AreEqual("KeptName", string.Join(",", NamesUsed(output, keep["A4"])));
    }

    [TestMethod]
    [DataRow("CfGone", "conditional format")]
    [DataRow("DvGone", "data validation")]
    [DataRow("Keep", "data validation")]
    public async Task TaintedConditionalFormatOrValidationFailsTheFile(string sheet, string description)
    {
        string input = Copy("ExtractLocations.xlsb", testDirectory);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, description, sheet);
    }

    [TestMethod]
    public async Task ConditionalFormatsValidationsAndSparklinesAmongKeptSheetsStay()
    {
        string input = Copy("ExtractLocations.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep", "CfIndirect");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(0, result.Changes!.FrozenFormulas);
        Assert.Contains(SheetExtractionEngine.IndirectLocationWarning(1), result.Warnings);
        List<Biff12Record> keep = Records(result.OutputPath!, SheetUri(result.OutputPath!, "Keep"));
        Assert.AreEqual(5, keep.Count(record => record.Type == XlsbExtractRecords.BeginCFRule));
        Assert.AreEqual(1, keep.Count(record => record.Type == XlsbExtractRecords.DataValidation));
        Assert.AreEqual(1, keep.Count(record => record.Type == 1053));
        Assert.AreEqual(1, keep.Count(record => record.Type == 1043));
    }

    [TestMethod]
    public void IndirectInAKeptConditionalFormatIsCountedNotFrozen()
    {
        string input = Copy("ExtractLocations.xlsb", testDirectory);

        SheetExtractionEngine.SheetExtractionReport report = XlsbSheetExtractor.Transform(
            new WorkbookFile(input, input, input, WorkbookFormat.Binary, 0, 1, null),
            ["CfIndirect"],
            new Dictionary<string, CellArea>(),
            keepVbaProject: false,
            CancellationToken.None);

        Assert.AreEqual(1, report.IndirectLocations);
        Assert.AreEqual(0, report.Changes.FrozenFormulas);
        Assert.IsEmpty(report.Warnings);
    }

    [TestMethod]
    public async Task KeepingOnlyHiddenSheetsFails()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidInput, "hidden", "Middle");
    }

    [TestMethod]
    [DataRow("sheet")]
    [DataRow("workbook")]
    public async Task UnknownRecordTypeFailsTheFileNamingIt(string where)
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string part = where == "sheet" ? SheetUri(input, "Calc") : WorkbookUri;
        Edit(input, part, records => records.Take(2).Append(new Biff12Record(999, [])).Concat(records.Skip(2)));

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "binary record type 999", "Summary", "Calc");
    }

    [TestMethod]
    public async Task DataModelFailsTheFile()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        AddPart(input, "/xl/model/item.data", "application/vnd.openxmlformats-officedocument.model+data", null, null, [1, 2, 3]);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "data model", "Summary");
    }

    [TestMethod]
    public async Task SlicerCacheFailsTheFile()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        AddPart(input, "/xl/slicerCaches/slicerCache1.bin", "application/vnd.ms-excel.slicerCache", null, null, [0]);

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "slicers", "Summary");
    }

    [TestMethod]
    public async Task ThumbnailAndVbaProjectAreDeletedByDefault()
    {
        string input = Copy("ExtractExternal.xlsb", testDirectory);
        AddPart(input, "/docProps/thumbnail.jpeg", "image/jpeg", SheetExtractionEngine.ThumbnailRelationship, null, [0xFF, 0xD8]);
        AddVbaProject(input);
        string workbookContentType = ContentType(input, WorkbookUri);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual("ExtractExternal_시트추출.xlsb", Path.GetFileName(result.OutputPath));
        Assert.IsFalse(PartExists(result.OutputPath!, "/docProps/thumbnail.jpeg"));
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/vbaProject.bin"));
        Assert.IsFalse(PartExists(result.OutputPath!, "/xl/vbaProjectSignature.bin"));
        Assert.AreEqual(workbookContentType, ContentType(result.OutputPath!, WorkbookUri));
        Assert.IsTrue(result.Changes!.RemovedVbaProject);
        Assert.AreEqual(SheetExtractionEngine.VbaProjectRemovedWarning(), result.Warnings[^1]);
    }

    [TestMethod]
    public async Task KeepVbaKeepsTheProjectAndWarns()
    {
        string input = Copy("ExtractExternal.xlsb", testDirectory);
        AddVbaProject(input);

        SheetExtractionFileResult result = await ExtractSingle(input, keepVbaProject: true, "Keep");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.IsFalse(result.Changes!.RemovedVbaProject);
        Assert.AreEqual(SheetExtractionEngine.VbaProjectKeptWarning(), result.Warnings[^1]);
        Assert.IsTrue(PartExists(result.OutputPath!, "/xl/vbaProject.bin"));
        Assert.IsTrue(PartExists(result.OutputPath!, "/xl/vbaProjectSignature.bin"));
    }

    [TestMethod]
    public async Task MacroCallersOnAKeptBinarySheetAreCounted()
    {
        string input = Copy("ExtractExternal.xlsb", testDirectory);
        AddVbaProject(input);
        string keep = SheetUri(input, "Keep");

        // As Excel writes a form button and a shape with a macro into an .xlsb: VML and DrawingML.
        AddPart(
            input,
            "/xl/drawings/vmlDrawing1.vml",
            "application/vnd.openxmlformats-officedocument.vmlDrawing",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
            keep,
            """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Button"><x:FmlaMacro>FormButtonMacro</x:FmlaMacro></x:ClientData></v:shape></xml>"""u8.ToArray());
        AddPart(
            input,
            "/xl/drawings/drawing1.xml",
            "application/vnd.openxmlformats-officedocument.drawing+xml",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
            keep,
            """<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:graphicFrame macro=""/></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:sp macro="ShapeMacro" textlink=""/></xdr:twoCellAnchor></xdr:wsDr>"""u8.ToArray());

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(SheetExtractionEngine.MacroCallerWarning(2), result.Warnings[^1]);
    }

    [TestMethod]
    public async Task ManualCalculationWarns()
    {
        string input = Copy("ExtractExternal.xlsb", testDirectory);
        Edit(input, WorkbookUri, records => records.Select(record =>
        {
            if (record.Type != XlsbExtractRecords.CalcProp)
            {
                return record;
            }

            byte[] data = (byte[])record.Data.Clone();
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), 0);
            return new Biff12Record(record.Type, data);
        }));

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.Contains(CachedFormulaValue.ManualCalculationWarning, result.Warnings);
    }

    [TestMethod]
    public async Task MalformedFormulaRecordIsAnInvalidWorkbook()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string sheet = SheetUri(input, "Summary");
        Edit(input, sheet, records =>
        {
            int index = CellIndex(records, "A2");
            byte[] data = (byte[])records[index].Data.Clone();
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(18), 0xFFFF);
            records[index] = new Biff12Record(records[index].Type, data);
            return records;
        });

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidWorkbook, "formula", "Summary");
    }

    [TestMethod]
    public async Task FormulaFixtureFreezesWhatReadsRemovedSheetsOrTheSheetSet()
    {
        string input = Copy("ExtractFormulas.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, FormulaSheets);

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        string output = result.OutputPath!;
        Dictionary<string, Biff12Record> k = Cells(output, "K");

        // =AGone, =SheetPos (GET.DOCUMENT), SUM(K:K2!A1) and =CMid3d over the removed Mid,
        // NAMES(), GET.DEF, SHEET(), and =Gone1!Loc*2.
        string[] frozen = ["A9", "A10", "A15", "A16", "A21", "A22", "C3", "C5"];
        Dictionary<string, Biff12Record> sourceK = Cells(input, "K");
        foreach ((string cell, Biff12Record record) in k)
        {
            bool wasFormula = XlsbFormulaCells.IsFormula(sourceK[cell].Type);
            Assert.AreEqual(wasFormula && frozen.Contains(cell), wasFormula && !XlsbFormulaCells.IsFormula(record.Type), cell);
        }

        // S: B1:B10 read the removed Gone1 through AGone.
        Assert.AreEqual(frozen.Length + 10, result.Changes!.FrozenFormulas);
        Assert.AreEqual(3, result.Changes.RemovedDefinedNames);
        string kept = string.Join(",", DefinedNames(output).Where(name => !name.StartsWith("_xlfn.", StringComparison.Ordinal)));
        Assert.AreEqual("BKeep,DefOf,K2!Loc,NameList,SheetPos,ZKeep", kept);
    }

    [TestMethod]
    [DataRow(1u, 2u, DisplayName = "as Excel saved it")]
    [DataRow(0u, 1u, DisplayName = "both ranges start left of their anchors")]
    [DataRow(1u, 1u, DisplayName = "C's range starts at B's anchor")]
    public async Task SharedRangeBelongsToTheCellItsRecordFollows(uint bFirstColumn, uint cFirstColumn)
    {
        // S: B1:B10 (=AGone+E1, frozen) and C1:C10 (=ZKeep+E1*10, kept), anchored at B1 and C1.
        // Moving a range's first column off its anchor keeps the anchor and overlaps the boxes.
        string input = Copy("ExtractFormulas.xlsb", testDirectory);
        EditSharedRanges(input, (anchor, data) =>
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), anchor == "B1" ? bFirstColumn : cFirstColumn));

        SheetExtractionFileResult result = await ExtractSingle(input, FormulaSheets);

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(18, result.Changes!.FrozenFormulas);
        string output = result.OutputPath!;
        Dictionary<string, Biff12Record> s = Cells(output, "S");
        for (int row = 1; row <= 10; row++)
        {
            Assert.AreEqual(XlsbFormulaCells.CellReal, s[$"B{row}"].Type, $"B{row}");
            Assert.AreEqual(XlsbFormulaCells.FormulaNumber, s[$"C{row}"].Type, $"C{row}");
        }

        List<Biff12Record> records = Records(output, SheetUri(output, "S"));
        int range = records.FindIndex(record => record.Type == XlsbExtractRecords.SharedFormula);
        Assert.AreEqual(range, records.FindLastIndex(record => record.Type == XlsbExtractRecords.SharedFormula));
        Assert.AreEqual(CellIndex(records, "C1") + 1, range);
        Assert.AreEqual(cFirstColumn, records[range].ReadUInt32(8));
    }

    [TestMethod]
    [DataRow("removed", 10, DisplayName = "no range")]
    [DataRow("shortened", 5, DisplayName = "range does not cover them")]
    public async Task CellsSharingAFormulaNoRangeDefinesForThemAreFrozen(string edit, int frozenMembers)
    {
        string input = Copy("ExtractFormulas.xlsb", testDirectory);
        Edit(input, SheetUri(input, "S"), records =>
        {
            int range = CellIndex(records, "C1") + 1;
            if (edit == "removed")
            {
                records.RemoveAt(range);
            }
            else
            {
                BinaryPrimitives.WriteUInt32LittleEndian(records[range].Data.AsSpan(4), 4);
            }

            return records;
        });

        SheetExtractionFileResult result = await ExtractSingle(input, FormulaSheets);

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(18 + frozenMembers, result.Changes!.FrozenFormulas);

        // Excel writes the anchor C1 as a PtgExp to itself, so without a range it cannot be read either.
        Dictionary<string, Biff12Record> s = Cells(result.OutputPath!, "S");
        Assert.AreEqual(edit == "removed" ? XlsbFormulaCells.CellReal : XlsbFormulaCells.FormulaNumber, s["C1"].Type);
        Assert.AreEqual(edit == "removed" ? XlsbFormulaCells.CellReal : XlsbFormulaCells.FormulaNumber, s["C5"].Type);
        Assert.AreEqual(XlsbFormulaCells.CellReal, s["C6"].Type);
        Assert.AreEqual(XlsbFormulaCells.FormulaNumber, s["D1"].Type);
    }

    [TestMethod]
    public async Task SharedRangeThatDoesNotCoverTheCellItFollowsIsAnInvalidWorkbook()
    {
        string input = Copy("ExtractFormulas.xlsb", testDirectory);
        EditSharedRanges(input, (anchor, data) =>
        {
            if (anchor == "B1")
            {
                BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), 2);
                BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(12), 2);
            }
        });

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidWorkbook, "does not directly follow a formula cell in its range", FormulaSheets);
    }

    [TestMethod]
    public async Task ArrayRangeMustStartAtTheCellItFollows()
    {
        // Summary's CSE range E1:E2, moved to start at D1: the array no longer starts at its anchor.
        string input = Copy("ExtractMain.xlsb", testDirectory);
        Edit(input, SheetUri(input, "Summary"), records =>
        {
            Biff12Record array = records.First(record => record.Type == XlsbExtractRecords.ArrayFormula && record.ReadUInt32(8) == 4);
            BinaryPrimitives.WriteUInt32LittleEndian(array.Data.AsSpan(8), 3);
            return records;
        });

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidWorkbook, "does not directly follow a formula cell in its range", "Summary", "Calc");
    }

    [TestMethod]
    public async Task FrozenDynamicArrayLosesItsCellMetadataPastItsValueMetadata()
    {
        // K!A20 (=SEQUENCE(3)+ZKeep) is written CellMeta, ValueMeta, formula; without K2 it freezes.
        string input = Copy("ExtractFormulas.xlsb", testDirectory);
        List<Biff12Record> source = Records(input, SheetUri(input, "K"));
        int sourceCell = CellIndex(source, "A20");
        Assert.AreEqual(XlsbExtractRecords.ValueMeta, source[sourceCell - 1].Type);
        Assert.AreEqual(XlsbExtractRecords.CellMeta, source[sourceCell - 2].Type);

        SheetExtractionFileResult result = await ExtractSingle(input, "K", "S");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        List<Biff12Record> records = Records(result.OutputPath!, SheetUri(result.OutputPath!, "K"));
        int cell = CellIndex(records, "A20");
        Assert.IsFalse(XlsbFormulaCells.IsFormula(records[cell].Type));
        Assert.AreEqual(XlsbExtractRecords.ValueMeta, records[cell - 1].Type);
        Assert.AreNotEqual(XlsbExtractRecords.CellMeta, records[cell - 2].Type);
    }

    [TestMethod]
    public async Task FutureRecordHeaderDeclaringFormulasFailsTheFile()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        Edit(input, SheetUri(input, "Calc"), records => records.Take(2).Append(new Biff12Record(1146, [4, 0, 0, 0, .. new byte[16]])).Concat(records.Skip(2)));

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "Sheet 'Calc' has binary record type 1146", "Summary", "Calc");
    }

    [TestMethod]
    public async Task EmptyDefinedNameIsKeptAndNotCounted()
    {
        // A macro name (fFunc, fProc) with no formula, then its four absent macro strings.
        string input = Copy("ExtractMain.xlsb", testDirectory);
        byte[] name = [.. Hex("0A000000 00 FFFFFFFF 05000000"), .. "Macro"u8.ToArray().SelectMany(letter => new[] { letter, (byte)0 }),
            .. Hex("00000000 00000000 FFFFFFFF FFFFFFFF FFFFFFFF FFFFFFFF FFFFFFFF")];
        Edit(input, WorkbookUri, records =>
        {
            records.Insert(records.FindLastIndex(record => record.Type == XlsbExtractRecords.Name) + 1, new Biff12Record(XlsbExtractRecords.Name, name));
            return records;
        });

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(3, result.Changes!.RemovedDefinedNames);
        Assert.AreEqual("Macro", DefinedNames(result.OutputPath!)[^1]);
    }

    [TestMethod]
    public async Task WorkbookWebPublishItemsAreDropped()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        Edit(input, WorkbookUri, records =>
        {
            int end = records.FindLastIndex(record => record.Type == XlsbExtractRecords.CalcProp) + 1;
            records.InsertRange(end,
            [
                new Biff12Record(XlsbExtractRecords.BeginWebPubItems, [1, 0, 0, 0]),
                new Biff12Record(XlsbExtractRecords.BeginWebPubItem, new byte[40]),
                new Biff12Record(XlsbExtractRecords.EndWebPubItem, []),
                new Biff12Record(XlsbExtractRecords.EndWebPubItems, []),
            ]);
            return records;
        });

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.IsFalse(Records(result.OutputPath!, WorkbookUri).Any(record => record.Type is >= 554 and <= 557));
    }

    [TestMethod]
    [DataRow(XlsbExtractRecords.BeginWebPubItems, "web-publish item group")]
    [DataRow(XlsbExtractRecords.UserBookView, "custom views")]
    public async Task UnsupportedWorkbookViewsAndPublishItemsFailTheFile(int type, string message)
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        // A web-publish group holding a foreign record, or a custom view.
        Edit(input, WorkbookUri, records =>
        {
            int end = records.FindLastIndex(record => record.Type == XlsbExtractRecords.CalcProp) + 1;
            records.InsertRange(end, [new Biff12Record(type, new byte[48]), new Biff12Record(999, []), new Biff12Record(XlsbExtractRecords.EndWebPubItems, [])]);
            return records;
        });

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, message, "Summary", "Calc");
    }

    [TestMethod]
    public async Task TableFormulaDefinitionsThatReadRemovedSheetsAreCounted()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string table = Workbook(input, workbook => workbook.Tables.Single(candidate => candidate.DisplayName == "CalcTable").Part.Uri.OriginalString);
        int before = Records(input, table).Count(record => record.Type == XlsbExtractRecords.ListCalculatedColumnFormula);

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(before - 2, result.Changes!.RemovedTableFormulaDefinitions);
        Assert.IsTrue(result.Changes.RemovedTableFormulaDefinitions > 0);
    }

    [TestMethod]
    public async Task UnchangedSheetPartKeepsItsBytesAndBinaryIndex()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Data", "Summary", "Calc", "Middle", "Last");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        int unchanged = 0;
        foreach (string sheet in SheetNames(input))
        {
            (byte[] sourceBytes, int sourceIndexes) = SheetPart(input, sheet);
            (byte[] outputBytes, int outputIndexes) = SheetPart(result.OutputPath!, sheet);
            bool same = sourceBytes.AsSpan().SequenceEqual(outputBytes);
            Assert.AreEqual(same ? sourceIndexes : 0, outputIndexes, sheet);
            unchanged += same && sourceIndexes > 0 ? 1 : 0;
        }

        // Summary (INDIRECT) and Calc (the data table) change; the others keep their indexes.
        Assert.IsTrue(unchanged >= 1, $"{unchanged} unchanged sheets with an index");
    }

    [TestMethod]
    public async Task SpillReferencesFreezeWhenADynamicArrayAnchorFreezes()
    {
        // ExtractSpill: Keep!A1:A3 spills =Gone!A1:A3; C1, F1, G1, and SpillName use A1# or E1#.
        string input = Copy("ExtractSpill.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Keep");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);

        // A1:A3 (the anchor and its two PtgExp cells), C1, F1, G1, and H1 (=SUM(SpillName)).
        Assert.AreEqual(7, result.Changes!.FrozenFormulas);
        Assert.AreEqual(1, result.Changes.RemovedDefinedNames);
        Assert.AreEqual("_xlfn.ANCHORARRAY,_xlfn.SEQUENCE", string.Join(",", DefinedNames(result.OutputPath!)));
        Dictionary<string, Biff12Record> cells = Cells(result.OutputPath!, "Keep");
        foreach (string reference in new[] { "A1", "A2", "A3", "C1", "F1", "G1", "H1" })
        {
            Assert.IsFalse(XlsbFormulaCells.IsFormula(cells[reference].Type), reference);
        }

        foreach (string reference in new[] { "E1", "E2", "E3" })
        {
            Assert.IsTrue(XlsbFormulaCells.IsFormula(cells[reference].Type), reference);
        }
    }

    [TestMethod]
    public async Task SpillReferencesStayWhenNoAnchorFreezes()
    {
        string input = Copy("ExtractSpill.xlsb", testDirectory);

        SheetExtractionFileResult result = await ExtractSingle(input, "Gone", "Keep");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(0, result.Changes!.FrozenFormulas);
        Assert.AreEqual(0, result.Changes.RemovedDefinedNames);
    }

    [TestMethod]
    public async Task HyperlinkWithATargetIsNotAPlaceInThisWorkbook()
    {
        // Give Summary's hyperlinks to Data an external target: their locations are then places in it.
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string summary = SheetUri(input, "Summary");
        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(input, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            package.GetPart(new Uri(summary, UriKind.Relative)).CreateRelationship(
                new Uri("file:///C:/Other.xlsx", UriKind.Absolute),
                System.IO.Packaging.TargetMode.External,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                "rIdOther");
        }

        int edited = 0;
        Edit(input, summary, records => records.Select(record =>
        {
            if (record.Type != XlsbExtractRecords.HLink ||
                !XlsbExtractRecords.Hyperlink(record).Location.Contains("Data", StringComparison.OrdinalIgnoreCase))
            {
                return record;
            }

            // rfx (16), then relId: Excel writes an empty string (cch 0), which becomes "rIdOther".
            Assert.AreEqual(0u, BinaryPrimitives.ReadUInt32LittleEndian(record.Data.AsSpan(16)));
            byte[] relationshipId = [.. BitConverter.GetBytes(8), .. "rIdOther"u8.ToArray().SelectMany(letter => new[] { letter, (byte)0 })];
            edited++;
            return new Biff12Record(record.Type, [.. record.Data.AsSpan(0, 16), .. relationshipId, .. record.Data.AsSpan(20)]);
        }));
        Assert.IsTrue(edited > 0);

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.AreEqual(SheetExtractionEngine.IndirectWarning(15), string.Join("|", result.Warnings));
    }

    [TestMethod]
    public async Task CalculatedFieldInAKeptPivotCacheFailsTheFile()
    {
        // BrtBeginPCDField of the calculated field "Amount" as Excel 16 wrote it: fLoadFmla is
        // bit 8 (00 01), not bit 6. Calc's pivot table uses this cache.
        string input = Copy("ExtractMain.xlsb", testDirectory);
        byte[] amount = Hex(
            "00 01 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 06 00 00 00 41 00 6D 00 6F 00 75 00 6E 00 74 00" +
            "0D 00 00 00 18 1D 00 00 00 00 18 1D 01 00 00 00 05 00 00 00 00");
        string cache = PivotCacheOf(input, "Calc");
        Edit(input, cache, records =>
        {
            records.Insert(records.FindIndex(record => record.Type == XlsbExtractRecords.BeginPcdField), new Biff12Record(XlsbExtractRecords.BeginPcdField, amount));
            return records;
        });

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "calculated fields", "Summary", "Calc");
    }

    [TestMethod]
    public async Task UnusedPivotCacheIsKeptUnlessItsSourceIsInTheWorkbook()
    {
        // Data's pivot table goes with Data; its cache, made an external-data source, stays.
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string cache = PivotCacheOf(input, "Data");
        Edit(input, cache, records => records.Select(record => record.Type == XlsbExtractRecords.BeginPcdSource
            ? new Biff12Record(record.Type, [1, 0, 0, 0, .. record.Data.AsSpan(4)])
            : record));

        SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");

        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        Assert.IsTrue(PartExists(result.OutputPath!, cache));
        Assert.AreEqual(2, Records(result.OutputPath!, WorkbookUri).Count(record => record.Type == XlsbExtractRecords.BeginPivotCacheId));
    }

    [TestMethod]
    [DataRow("Calc", "BName_Kept", true, DisplayName = "kept name")]
    [DataRow("Calc", "LocalOnCalc", true, DisplayName = "local name of the kept sheet")]
    [DataRow("Calc", "CalcTable", true, DisplayName = "table on the kept sheet")]
    [DataRow("Calc", "AName_Removed", false, DisplayName = "name reading a removed sheet")]
    [DataRow("Calc", "CName_UsesTainted", false, DisplayName = "name reading a tainted name")]
    [DataRow("Calc", "DataTable", false, DisplayName = "table on a removed sheet")]
    [DataRow("Data", "LocalOnData", false, DisplayName = "local name of a removed sheet")]
    public async Task KeptPivotTableWhoseCacheNamesItsSourceBesideASheetFollowsTheName(string sheet, string name, bool succeeds)
    {
        // Calc's cache made a named source with fLoadSheet (BrtBeginPCDSRange 2.4.167): flags,
        // then sheetName and namedRange as XLWideStrings.
        string input = Copy("ExtractMain.xlsb", testDirectory);
        string cache = PivotCacheOf(input, "Calc");
        Edit(input, cache, records => records.Select(record => record.Type == XlsbExtractRecords.BeginPcdSRange
            ? new Biff12Record(record.Type, [0x01, 0x00, 0x02, .. WideString(sheet), .. WideString(name)])
            : record));

        if (succeeds)
        {
            SheetExtractionFileResult result = await ExtractSingle(input, "Summary", "Calc");
            Assert.IsTrue(result.Succeeded, result.ErrorMessage);
            Assert.IsTrue(PartExists(result.OutputPath!, cache));
        }
        else
        {
            await AssertFailsWithoutOutput(input, WorkbookFailureKind.UnsupportedWorkbookContent, "pivot table", "Summary", "Calc");
        }
    }

    [TestMethod]
    public async Task TablesSharingAnIdentifierAreAnInvalidWorkbook()
    {
        string input = Copy("ExtractMain.xlsb", testDirectory);
        uint first = Records(input, "/xl/tables/table1.bin").Single(record => record.Type == XlsbExtractRecords.BeginList).ReadUInt32(20);
        Edit(input, "/xl/tables/table2.bin", records => records.Select(record =>
        {
            if (record.Type == XlsbExtractRecords.BeginList)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(record.Data.AsSpan(20), first);
            }

            return record;
        }));

        await AssertFailsWithoutOutput(input, WorkbookFailureKind.InvalidWorkbook, "share an identifier", "Summary", "Calc");
    }

    [TestMethod]
    public void ListValidationItemsHoldNoReferences()
    {
        // BrtDValList (2.4.358) holds string constants only; Excel 16 writes a literal list as a
        // PtgStr in BrtDVal instead.
        Assert.AreEqual(XlsbSheetRecordRole.FormulaFree, XlsbExtractRecords.SheetRole(XlsbExtractRecords.DataValidationList));
    }

    private static string PivotCacheOf(string path, string sheet)
    {
        string sheetUri = SheetUri(path, sheet);
        using System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        System.IO.Packaging.PackagePart pivotTable = XlsbPackage
            .GetRelatedParts(package.GetPart(new Uri(sheetUri, UriKind.Relative)), XlsbExtractWorkbook.PivotTableRelationship)
            .Single();
        return XlsbPackage.GetRelatedParts(pivotTable, XlsbExtractWorkbook.PivotCacheDefinitionRelationship).Single().Uri.OriginalString;
    }

    private static byte[] WideString(string value) =>
        [.. BitConverter.GetBytes((uint)value.Length), .. System.Text.Encoding.Unicode.GetBytes(value)];

    private static byte[] Hex(string hex) => Convert.FromHexString(hex.Replace(" ", string.Empty, StringComparison.Ordinal));

    private static (byte[] Bytes, int Indexes) SheetPart(string path, string sheet)
    {
        string uri = SheetUri(path, sheet);
        using System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        System.IO.Packaging.PackagePart part = package.GetPart(new Uri(uri, UriKind.Relative));
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using MemoryStream copy = new();
        stream.CopyTo(copy);
        return (copy.ToArray(), part.GetRelationshipsByType(XlsbSheetExtractor.BinaryIndexRelationship).Count());
    }

    private static void EditSharedRanges(string path, Action<string, byte[]> edit) =>
        Edit(path, SheetUri(path, "S"), records =>
        {
            foreach (string anchor in SharedAnchors)
            {
                Biff12Record range = records[CellIndex(records, anchor) + 1];
                Assert.AreEqual(XlsbExtractRecords.SharedFormula, range.Type);
                edit(anchor, range.Data);
            }

            return records;
        });

    private static string Xtis(string path) =>
        Workbook(path, workbook => string.Join(" ", workbook.Xtis.Select(xti => $"({xti.SupportingLink},{xti.FirstSheet},{xti.LastSheet})")));

    private static string[] NamesUsed(string path, Biff12Record formula) =>
        Workbook(path, workbook => Tokens(formula).Names.Select(token => workbook.Names[(int)token.NameIndex - 1].Info.Name).ToArray());

    private Task<SheetExtractionFileResult> ExtractSingle(string input, params string[] sheets) =>
        ExtractSingle(input, keepVbaProject: false, sheets);

    private async Task<SheetExtractionFileResult> ExtractSingle(string input, bool keepVbaProject, params string[] sheets)
    {
        SheetExtractionBatchResult batch = await SheetExtractionEngine.ExtractAsync(
            new SheetExtractionRequest([input], outputDirectory, sheets) { KeepVbaProject = keepVbaProject });
        return batch.Files.Single();
    }

    // A project with one signature, as the OpenXML tests build it; only the project reaches the signature.
    private static void AddVbaProject(string path)
    {
        AddPart(path, "/xl/vbaProject.bin", "application/vnd.ms-office.vbaProject", OpenXmlExtractWorkbook.VbaProjectRelationship, WorkbookUri, [0xD0, 0xCF]);
        AddPart(
            path,
            "/xl/vbaProjectSignature.bin",
            "application/vnd.ms-office.vbaProjectSignature",
            "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
            "/xl/vbaProject.bin",
            [1]);
    }

    private static string ContentType(string path, string uri)
    {
        using System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return package.GetPart(new Uri(uri, UriKind.Relative)).ContentType;
    }

    private async Task AssertFailsWithoutOutput(string input, WorkbookFailureKind kind, string messagePart, params string[] sheets)
    {
        SheetExtractionFileResult result = await ExtractSingle(input, sheets);

        Assert.AreEqual(kind, result.FailureKind, result.ErrorMessage);
        StringAssert.Contains(result.ErrorMessage, messagePart);
        Assert.IsNull(result.Changes);
        Assert.IsNull(result.OutputPath);
        Assert.IsFalse(Directory.Exists(outputDirectory) && Directory.EnumerateFileSystemEntries(outputDirectory).Any());
    }
}
