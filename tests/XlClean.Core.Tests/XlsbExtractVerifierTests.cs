namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.XlsbTestFiles;

/// <summary>
/// The .xlsb verifier passes a real extraction and rejects outputs corrupted in the ways a
/// transform defect would corrupt them.
/// </summary>
[TestClass]
public sealed class XlsbExtractVerifierTests
{
    private static readonly string[] SummaryAndCalc = ["Summary", "Calc"];

    private string testDirectory = null!;

    [TestInitialize]
    public void Initialize()
    {
        testDirectory = Path.Combine(
            Path.GetTempPath(),
            "XlClean.Tests",
            Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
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
    public void RealExtractionPasses()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);

        XlsbExtractVerifier.Verify(source, output, SummaryAndCalc, changes, CancellationToken.None);
    }

    [TestMethod]
    public void KeptFormulaPointingAtAnotherNameFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        uint other = (uint)Workbook(output, workbook => workbook.Names.ToList().FindIndex(name => name.Info.Name == "BName_Kept")) + 1;
        EditCell(output, "Summary", "A7", record =>
        {
            XlsbFormulaSpan span = XlsbExtractRecords.CellFormula(record);
            int offset = span.RgceOffset + XlsbTokens.Walk(span.Tokens(record)).Names.Single().Offset;
            BinaryPrimitives.WriteUInt32LittleEndian(record.Data.AsSpan(offset), other);
        });

        AssertFails(source, output, changes, "defined name changed meaning");
    }

    [TestMethod]
    public void ExternSheetEntryPointingAtAnotherSheetFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);

        // Entry 1 names Calc; point it at Summary.
        Edit(output, WorkbookUri, records => records.Select(record =>
        {
            if (record.Type == XlsbExtractRecords.ExternSheet)
            {
                BinaryPrimitives.WriteInt32LittleEndian(record.Data.AsSpan(4 + 12 + 4), 0);
                BinaryPrimitives.WriteInt32LittleEndian(record.Data.AsSpan(4 + 12 + 8), 0);
            }

            return record;
        }));

        AssertFails(source, output, changes, "sheet reference changed meaning");
    }

    [TestMethod]
    public void FrozenCellWithAnotherValueFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        EditCell(output, "Summary", "A1", record => BinaryPrimitives.WriteDoubleLittleEndian(record.Data.AsSpan(8), 99));

        AssertFails(source, output, changes, "neither kept nor its saved value");
    }

    [TestMethod]
    public void KeptCellWhoseSharedDefinitionWasDroppedFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        Edit(output, SheetUri(output, "Summary"), records => records.Where(record => record.Type != XlsbExtractRecords.SharedFormula));

        AssertFails(source, output, changes, "definition was removed");
    }

    [TestMethod]
    public void ExcelSharedFormulasPassTheStructureCheck()
    {
        List<Biff12Record> records = FormulaSheet();

        AssertStructure(records, null);
    }

    [TestMethod]
    public void RangeLeftAfterAFrozenAnchorFailsTheStructureCheck()
    {
        // The reviewer's case: B1 became a value, and its range stayed behind it.
        List<Biff12Record> records = FormulaSheet();
        int b1 = CellIndex(records, "B1");
        records[b1] = XlsbFormulaCells.ToValueRecord(records[b1]);

        AssertStructure(records, "does not directly follow a kept formula cell");
    }

    [TestMethod]
    public void RangeThatDoesNotCoverTheCellItFollowsFailsTheStructureCheck()
    {
        List<Biff12Record> records = FormulaSheet();
        int range = CellIndex(records, "C1") + 1;
        BinaryPrimitives.WriteUInt32LittleEndian(records[range].Data.AsSpan(8), 3);
        BinaryPrimitives.WriteUInt32LittleEndian(records[range].Data.AsSpan(12), 3);

        AssertStructure(records, "does not directly follow a kept formula cell in its range");
    }

    [TestMethod]
    public void MemberWithoutACoveringRangeFailsTheStructureCheck()
    {
        List<Biff12Record> records = FormulaSheet();

        // C1:C10 shortened to C1:C5 leaves C6:C10 pointing at C1 outside its range.
        BinaryPrimitives.WriteUInt32LittleEndian(records[CellIndex(records, "C1") + 1].Data.AsSpan(4), 4);
        AssertStructure(records, "does not cover it");

        records = FormulaSheet();
        records.RemoveAt(CellIndex(records, "C1") + 1);
        AssertStructure(records, "definition was removed");
    }

    [TestMethod]
    public void CellMetadataDroppedBeforeAKeptCellFails()
    {
        // Before a kept formula: F1's dynamic-array metadata.
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        Edit(output, SheetUri(output, "Summary"), records =>
        {
            records.RemoveAt(CellIndex(records, "F1") - 1);
            return records;
        });

        AssertFails(source, output, changes, "cell metadata was dropped before a cell that was not frozen");
    }

    [TestMethod]
    public void CellMetadataDroppedBeforeAValueCellFails()
    {
        string source = Copy("ExtractMain.xlsb", testDirectory);
        Biff12Record meta = Records(source, SheetUri(source, "Summary")).First(record => record.Type == XlsbExtractRecords.CellMeta);
        Edit(source, SheetUri(source, "Calc"), records =>
        {
            records.Insert(records.FindIndex(record => record.Type == XlsbFormulaCells.CellReal), meta);
            return records;
        });
        (string output, SheetExtractionChanges changes) = Extract(source, SummaryAndCalc);
        XlsbExtractVerifier.Verify(source, output, SummaryAndCalc, changes, CancellationToken.None);
        Edit(output, SheetUri(output, "Calc"), records => records.Where(record => record.Type != XlsbExtractRecords.CellMeta));

        AssertFails(source, output, changes, "cell metadata was dropped before a cell that was not frozen");
    }

    [TestMethod]
    public void ChangedSheetThatKeepsItsBinaryIndexFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);

        // Put Summary's index back: its offsets describe the source stream, not the rewritten one.
        string summary = SheetUri(source, "Summary");
        (string indexUri, Uri target, string contentType, string id, byte[] index) = BinaryIndex(source, summary);
        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(output, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Uri uri = new(indexUri, UriKind.Relative);
            using (Stream stream = package.CreatePart(uri, contentType).GetStream(FileMode.Create, FileAccess.Write))
            {
                stream.Write(index);
            }

            package.GetPart(new Uri(summary, UriKind.Relative)).CreateRelationship(target, System.IO.Packaging.TargetMode.Internal, XlsbSheetExtractor.BinaryIndexRelationship, id);
        }

        AssertFails(source, output, changes, "changed but kept its binary index");
    }

    [TestMethod]
    public void KeptFormulaCellWithAnotherRecordTypeFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        Edit(output, SheetUri(output, "Summary"), records =>
        {
            int index = CellIndex(records, "A2");
            records[index] = new Biff12Record(XlsbFormulaCells.FormulaBoolean, records[index].Data);
            return records;
        });

        AssertFails(source, output, changes, "changed its record type");
    }

    [TestMethod]
    public void UnusedSharedStringFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        Edit(output, "/xl/sharedStrings.bin", records =>
        {
            Biff12Record item = records.First(record => record.Type == XlsbExtractRecords.SstItem);
            int end = records.FindLastIndex(record => record.Type == XlsbExtractRecords.SstItem);
            records.Insert(end + 1, item);
            return records;
        });

        AssertFails(source, output, changes, "strings no kept cell uses");
    }

    [TestMethod]
    public void KeptPivotTableWithoutItsCacheIdFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        Edit(output, WorkbookUri, records =>
        {
            int begin = records.FindIndex(record => record.Type == XlsbExtractRecords.BeginPivotCacheId);
            int end = records.FindIndex(begin, record => record.Type == XlsbExtractRecords.EndPivotCacheId);
            records.RemoveRange(begin, end - begin + 1);
            return records;
        });

        AssertFails(source, output, changes, "pivot cache");
    }

    [TestMethod]
    public void RemovedSheetPartLeftBehindFails()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        AddPart(output, "/xl/worksheets/sheet1.bin", "application/vnd.ms-excel.worksheet", null, null, [0, 0]);

        AssertFails(source, output, changes, "removed sheet 'Data' remains");
    }

    [TestMethod]
    public void MisreportedCountsFail()
    {
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);

        AssertFails(source, output, changes with { FrozenFormulas = changes.FrozenFormulas + 1 }, "were frozen, but the extraction reported");
        AssertFails(source, output, changes with { RemovedDefinedNames = 0 }, "defined names were deleted");
        AssertFails(
            source,
            output,
            changes with { RemovedTableFormulaDefinitions = changes.RemovedTableFormulaDefinitions + 1 },
            "table formula definitions were removed");
    }

    [TestMethod]
    public void KeptSpanOverARemovedMiddleSheetFailsEvenWithBothEndsKept()
    {
        string[] sheets = ["Summary", "Calc", "Last"];
        (string source, string output, SheetExtractionChanges changes) = Extract(sheets);

        // Put back =SUM(Calc:Last!A1), and point its Xti at the kept Calc and Last: by sheet names
        // it means what it meant, but in the source it covered Middle.
        Biff12Record original = Cells(source, "Summary")["A5"];
        int ixti = Tokens(original).Sheets.Single().Ixti;
        Edit(output, SheetUri(output, "Summary"), records =>
        {
            records[CellIndex(records, "A5")] = original;
            return records;
        });
        Edit(output, WorkbookUri, records => records.Select(record =>
        {
            if (record.Type == XlsbExtractRecords.ExternSheet)
            {
                BinaryPrimitives.WriteInt32LittleEndian(record.Data.AsSpan(4 + (12 * ixti) + 4), 1);
                BinaryPrimitives.WriteInt32LittleEndian(record.Data.AsSpan(4 + (12 * ixti) + 8), 2);
            }

            return record;
        }));

        AssertFails(source, output, changes with { FrozenFormulas = changes.FrozenFormulas - 1 }, "spans removed sheet 'Middle'");
    }

    private static void AssertFails(string source, string output, SheetExtractionChanges changes, string message)
    {
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => XlsbExtractVerifier.Verify(source, output, changes.KeptSheets, changes, CancellationToken.None));
        StringAssert.Contains(exception.Message, message);
    }

    private static (string Uri, Uri Target, string ContentType, string Id, byte[] Content) BinaryIndex(string path, string sheetUri)
    {
        using System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        System.IO.Packaging.PackagePart sheet = package.GetPart(new Uri(sheetUri, UriKind.Relative));
        System.IO.Packaging.PackageRelationship relationship = sheet.GetRelationshipsByType(XlsbSheetExtractor.BinaryIndexRelationship).Single();
        Uri target = System.IO.Packaging.PackUriHelper.ResolvePartUri(sheet.Uri, relationship.TargetUri);
        System.IO.Packaging.PackagePart index = package.GetPart(target);
        using Stream stream = index.GetStream(FileMode.Open, FileAccess.Read);
        using MemoryStream copy = new();
        stream.CopyTo(copy);
        return (target.OriginalString, relationship.TargetUri, index.ContentType, relationship.Id, copy.ToArray());
    }

    private static void AssertStructure(List<Biff12Record> records, string? message)
    {
        XlsbExtractVerifier.SharedFormulaStructure structure = new("sheet 'S'");
        void Check()
        {
            foreach (Biff12Record record in records)
            {
                structure.Read(record);
            }

            structure.Finish();
        }

        if (message is null)
        {
            Check();
            return;
        }

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(Check);
        StringAssert.Contains(exception.Message, message);
    }

    // ExtractFormulas' S: B1:B10 and C1:C10 are shared formulas Excel saved, anchored at row 1.
    private List<Biff12Record> FormulaSheet()
    {
        string path = Copy("ExtractFormulas.xlsb", testDirectory, $"{Guid.NewGuid():N}.xlsb");
        return Records(path, SheetUri(path, "S"));
    }

    private static void EditCell(string path, string sheet, string reference, Action<Biff12Record> edit) =>
        Edit(path, SheetUri(path, sheet), records =>
        {
            edit(records[CellIndex(records, reference)]);
            return records;
        });

    private (string Source, string Output, SheetExtractionChanges Changes) Extract(string[] sheets)
    {
        string source = Copy("ExtractMain.xlsb", testDirectory);
        (string output, SheetExtractionChanges changes) = Extract(source, sheets);
        return (source, output, changes);
    }

    private (string Output, SheetExtractionChanges Changes) Extract(string source, string[] sheets)
    {
        string output = Path.Combine(testDirectory, "Output.xlsb");
        File.Copy(source, output);
        SheetExtractionEngine.SheetExtractionReport report = XlsbSheetExtractor.Transform(
            new WorkbookFile(output, source, source, WorkbookFormat.Binary, 0, 1, null),
            sheets,
            CancellationToken.None);
        return (output, report.Changes);
    }
}
