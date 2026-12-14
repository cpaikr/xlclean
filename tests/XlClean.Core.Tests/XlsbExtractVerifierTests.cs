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
    private static readonly Dictionary<string, CellArea> NoRanges = [];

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

        XlsbExtractVerifier.Verify(source, output, SummaryAndCalc, NoRanges, keepVbaProject: false, changes, CancellationToken.None);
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
        XlsbExtractVerifier.Verify(source, output, SummaryAndCalc, NoRanges, keepVbaProject: false, changes, CancellationToken.None);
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

    [TestMethod]
    public void KeptDataTableFailsWhenOtherFormulasWereFrozen()
    {
        // With every sheet kept only Summary's INDIRECT cells and Calc's data table freeze. Put
        // Calc back as it was, binary index included: the data table stays beside frozen cells.
        string[] everySheet = ["Data", "Summary", "Calc", "Middle", "Last"];
        (string source, string output, SheetExtractionChanges changes) = Extract(everySheet);
        string calc = SheetUri(source, "Calc");
        (string indexUri, Uri target, string contentType, string id, byte[] index) = BinaryIndex(source, calc);
        using (System.IO.Packaging.Package sourcePackage = System.IO.Packaging.Package.Open(source, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(output, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            using (Stream from = sourcePackage.GetPart(new Uri(calc, UriKind.Relative)).GetStream(FileMode.Open, FileAccess.Read))
            using (Stream to = package.GetPart(new Uri(calc, UriKind.Relative)).GetStream(FileMode.Create, FileAccess.Write))
            {
                from.CopyTo(to);
            }

            using (Stream stream = package.CreatePart(new Uri(indexUri, UriKind.Relative), contentType).GetStream(FileMode.Create, FileAccess.Write))
            {
                stream.Write(index);
            }

            package.GetPart(new Uri(calc, UriKind.Relative)).CreateRelationship(target, System.IO.Packaging.TargetMode.Internal, XlsbSheetExtractor.BinaryIndexRelationship, id);
        }

        AssertFails(source, output, changes with { FrozenFormulas = changes.FrozenFormulas - 1 }, "keeps a data table, but other formulas were frozen");
    }

    [TestMethod]
    public void KeptSpillReferenceFailsWhenAnArrayAnchorFroze()
    {
        // ExtractSpill without Gone freezes the A1:A3 anchor and F1's =SUM(E1#); put F1 back.
        string source = Copy("ExtractSpill.xlsb", testDirectory);
        string[] keep = ["Keep"];
        (string output, SheetExtractionChanges changes) = Extract(source, keep);
        Biff12Record original = Cells(source, "Keep")["F1"];
        Edit(output, SheetUri(output, "Keep"), records =>
        {
            records[CellIndex(records, "F1")] = original;
            return records;
        });

        AssertFails(source, output, changes with { FrozenFormulas = changes.FrozenFormulas - 1 }, "uses the spill operator");
    }

    [TestMethod]
    public void RemovedNameThatReadsOnlyKeptSheetsFails()
    {
        // A macro name with no formula reads nothing, so the extraction keeps it.
        string source = Copy("ExtractMain.xlsb", testDirectory);
        byte[] name = [.. Convert.FromHexString("0A00000000FFFFFFFF05000000"), .. "Macro"u8.ToArray().SelectMany(letter => new[] { letter, (byte)0 }),
            .. Convert.FromHexString("0000000000000000FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF")];
        Edit(source, WorkbookUri, records =>
        {
            records.Insert(records.FindLastIndex(record => record.Type == XlsbExtractRecords.Name) + 1, new Biff12Record(XlsbExtractRecords.Name, name));
            return records;
        });
        (string output, SheetExtractionChanges changes) = Extract(source, SummaryAndCalc);
        Edit(output, WorkbookUri, records => records.Where(record => record.Type != XlsbExtractRecords.Name || !record.Data.AsSpan().SequenceEqual(name)));

        AssertFails(source, output, changes with { RemovedDefinedNames = changes.RemovedDefinedNames + 1 }, "Defined name 'Macro' was removed");
    }

    [TestMethod]
    public void LostRelationshipFails()
    {
        // The styles part stays, unreachable; the workbook's relationship to it is what went.
        (string source, string output, SheetExtractionChanges changes) = Extract(SummaryAndCalc);
        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(output, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            System.IO.Packaging.PackagePart workbook = package.GetPart(new Uri(WorkbookUri, UriKind.Relative));
            workbook.DeleteRelationship(workbook.GetRelationshipsByType("http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles").Single().Id);
            package.DeletePart(new Uri("/xl/styles.bin", UriKind.Relative));
        }

        AssertFails(source, output, changes, "Part '/xl/styles.bin' was removed");
    }

    [TestMethod]
    public void PivotCachesThatTradedPlacesFail()
    {
        // Data's and Calc's pivot tables each keep their cache; swap the ids the workbook lists.
        string[] sheets = ["Data", "Summary", "Calc"];
        (string source, string output, SheetExtractionChanges changes) = Extract(sheets);
        Edit(output, WorkbookUri, records =>
        {
            Biff12Record[] ids = [.. records.Where(record => record.Type == XlsbExtractRecords.BeginPivotCacheId)];
            Assert.HasCount(2, ids);
            uint first = ids[0].ReadUInt32(0);
            BinaryPrimitives.WriteUInt32LittleEndian(ids[0].Data, ids[1].ReadUInt32(0));
            BinaryPrimitives.WriteUInt32LittleEndian(ids[1].Data, first);
            return records;
        });

        AssertFails(source, output, changes, "now names another cache than in the source");
    }

    [TestMethod]
    public void CellThatOwnsARangeButSharesAnotherCellsFormulaFailsTheStructureCheck()
    {
        // Widen B1's range over column C and point C1, which owns C1:C10, at B1.
        List<Biff12Record> records = FormulaSheet();
        int b1 = CellIndex(records, "B1");
        int c1 = CellIndex(records, "C1");
        BinaryPrimitives.WriteUInt32LittleEndian(records[b1 + 1].Data.AsSpan(12), 2);
        records[c1] = new Biff12Record(records[b1].Type, [.. records[c1].Data.AsSpan(0, 4), .. records[b1].Data.AsSpan(4)]);

        AssertStructure(records, "owns a shared or array formula");
    }

    [TestMethod]
    public void ChartSpanOverARemovedMiddleSheetFailsEvenWithBothEndsKept()
    {
        string[] sheets = ["Summary", "Calc", "Last"];
        (string source, string output, SheetExtractionChanges changes) = Extract(sheets);

        // The same chart series in both files, so the part is unchanged: by the output's sheets
        // Calc:Last is two neighbours, but in the source it covered Middle.
        foreach (string path in new[] { source, output })
        {
            using System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            System.IO.Packaging.PackagePart chart = package.GetPart(new Uri("/xl/charts/chart1.xml", UriKind.Relative));
            string xml;
            using (StreamReader reader = new(chart.GetStream(FileMode.Open, FileAccess.Read)))
            {
                xml = reader.ReadToEnd();
            }

            StringAssert.Contains(xml, "<c:f>Calc!$A$1:$A$5</c:f>");
            using StreamWriter writer = new(chart.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml.Replace("<c:f>Calc!$A$1:$A$5</c:f>", "<c:f>Calc:Last!$A$1:$A$5</c:f>", StringComparison.Ordinal));
        }

        AssertFails(source, output, changes, "spans sheets of the source that the output does not have");
    }

    [TestMethod]
    public void RelationshipKeptAfterItsTargetWasRemovedFails()
    {
        // The thumbnail part may go, but then its relationship must go with it.
        Uri thumbnail = new("/docProps/thumbnail.jpeg", UriKind.Relative);
        string source = Copy("ExtractMain.xlsb", testDirectory);
        string relationshipId;
        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(source, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            using (Stream content = package.CreatePart(thumbnail, "image/jpeg").GetStream(FileMode.Create, FileAccess.Write))
            {
                content.Write([0xFF, 0xD8]);
            }

            relationshipId = package.CreateRelationship(
                thumbnail,
                System.IO.Packaging.TargetMode.Internal,
                SheetExtractionEngine.ThumbnailRelationship).Id;
        }

        (string output, SheetExtractionChanges changes) = Extract(source, SummaryAndCalc);
        XlsbExtractVerifier.Verify(source, output, SummaryAndCalc, NoRanges, keepVbaProject: false, changes, CancellationToken.None);

        using (System.IO.Packaging.Package package = System.IO.Packaging.Package.Open(output, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            package.CreateRelationship(
                thumbnail,
                System.IO.Packaging.TargetMode.Internal,
                SheetExtractionEngine.ThumbnailRelationship,
                relationshipId);
        }

        AssertFails(source, output, changes, "whose target '/docProps/thumbnail.jpeg' was removed");
    }

    [TestMethod]
    public void VbaProjectMustBeGoneByDefaultAndKeptOnRequest()
    {
        string source = Copy("ExtractExternal.xlsb", testDirectory);
        AddPart(source, "/xl/vbaProject.bin", "application/vnd.ms-office.vbaProject", OpenXmlExtractWorkbook.VbaProjectRelationship, WorkbookUri, [0xD0, 0xCF]);
        string[] keep = ["Keep"];
        (string output, SheetExtractionChanges changes) = Extract(source, keep);
        string removed = Path.Combine(testDirectory, "Removed.xlsb");
        File.Move(output, removed);
        (string kept, SheetExtractionChanges keptChanges) = Extract(source, keep, keepVbaProject: true);

        Assert.IsTrue(XlsbExtractVerifier.Verify(source, removed, keep, NoRanges, keepVbaProject: false, changes, CancellationToken.None).RemovedVbaProject);
        Assert.IsFalse(XlsbExtractVerifier.Verify(source, kept, keep, NoRanges, keepVbaProject: true, keptChanges, CancellationToken.None).RemovedVbaProject);

        // The project left behind in default mode; the project missing when it was to be kept.
        ExtractVerificationException leftBehind = Assert.ThrowsExactly<ExtractVerificationException>(
            () => XlsbExtractVerifier.Verify(source, kept, keep, NoRanges, keepVbaProject: false, keptChanges, CancellationToken.None));
        StringAssert.Contains(leftBehind.Message, "VBA project was to be removed");
        ExtractVerificationException missing = Assert.ThrowsExactly<ExtractVerificationException>(
            () => XlsbExtractVerifier.Verify(source, removed, keep, NoRanges, keepVbaProject: true, changes, CancellationToken.None));
        StringAssert.Contains(missing.Message, "/xl/vbaProject.bin");
    }

    [TestMethod]
    public void UserFunctionCallKeptAfterTheProjectWentFails()
    {
        string source = Copy("ExtractUserFunctions.xlsb", testDirectory);
        AddPart(source, "/xl/vbaProject.bin", "application/vnd.ms-office.vbaProject", OpenXmlExtractWorkbook.VbaProjectRelationship, WorkbookUri, [0xD0, 0xCF]);
        string[] keep = ["Keep", "Keep2"];
        (string output, SheetExtractionChanges changes) = Extract(source, keep);
        Assert.IsTrue(XlsbExtractVerifier.Verify(source, output, keep, NoRanges, keepVbaProject: false, changes, CancellationToken.None).RemovedVbaProject);

        // Put =MyFunc(1) back into A1, as a transform that missed the call would leave it.
        List<Biff12Record> sourceRecords = Records(source, SheetUri(source, "Keep"));
        Biff12Record sourceCell = sourceRecords[CellIndex(sourceRecords, "A1")];
        Edit(output, SheetUri(output, "Keep"), records =>
        {
            records[CellIndex(records, "A1")] = sourceCell;
            return records;
        });

        AssertFails(source, output, changes, "calls a function of the removed VBA project");
    }

    private static void AssertFails(string source, string output, SheetExtractionChanges changes, string message)
    {
        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => XlsbExtractVerifier.Verify(source, output, changes.KeptSheets, NoRanges, keepVbaProject: false, changes, CancellationToken.None));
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

    private (string Output, SheetExtractionChanges Changes) Extract(string source, string[] sheets, bool keepVbaProject = false)
    {
        string output = Path.Combine(testDirectory, "Output.xlsb");
        File.Copy(source, output);
        SheetExtractionEngine.SheetExtractionReport report = XlsbSheetExtractor.Transform(
            new WorkbookFile(output, source, source, WorkbookFormat.Binary, 0, 1, null),
            sheets,
            NoRanges,
            keepVbaProject,
            CancellationToken.None);
        return (output, report.Changes);
    }
}
