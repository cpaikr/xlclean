namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.Globalization;
using System.IO.Packaging;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.XlsbTestFiles;

/// <summary>
/// The .xlsb verifier must accept the engine's output for a limited sheet and reject each change
/// to it that "Verification before publish" in plans/extract-range.md forbids.
/// </summary>
[TestClass]
public sealed class XlsbExtractRangeVerifierTests
{
    private static readonly string[] DataAndOther = ["Data", "Other"];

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
    public void AcceptsTheEngineOutputAndCountsTheCellsItRemoved()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");

        SheetExtractionEngine.ExtractVerification verification = extraction.Verify();

        Assert.AreEqual(43, verification.RemovedCells);
        Assert.AreEqual("Data=B2:F12", string.Join(',', verification.KeptRanges.Select(range => $"{range.Sheet}={range.Range}")));
        Assert.IsFalse(verification.RemovedVbaProject);
    }

    [TestMethod]
    public void RejectsARowOutsideTheRange()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "Data"));
        int row13 = source.FindIndex(record => record.Type == XlsbExtractRecords.RowHeader && record.ReadUInt32(0) == 12);
        extraction.EditSheet("Data", records =>
        {
            records.InsertRange(records.FindIndex(record => record.Type == XlsbExtractRecords.EndSheetData), source.Skip(row13).Take(2));
            return records;
        });

        extraction.AssertRejected("missing or out of order");
    }

    [TestMethod]
    public void RejectsACellOutsideTheRange()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "Data"));
        Biff12Record a2 = source[CellIndex(source, "A2")];
        extraction.EditSheet("Data", records =>
        {
            records.Insert(CellIndex(records, "B2"), a2);
            return records;
        });

        extraction.AssertRejected("In sheet 'Data'");
    }

    [TestMethod]
    public void RejectsALostCellInsideTheRange()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        extraction.EditSheet("Data", records =>
        {
            records.RemoveAt(CellIndex(records, "D2"));
            return records;
        });

        extraction.AssertRejected("In sheet 'Data'");
    }

    [TestMethod]
    public void RejectsAChangedRow()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        extraction.EditSheet("Data", records =>
        {
            int row = records.FindIndex(record => record.Type == XlsbExtractRecords.RowHeader);
            byte[] data = (byte[])records[row].Data.Clone();
            data[11] ^= 0x10;
            records[row] = new Biff12Record(records[row].Type, data);
            return records;
        });

        extraction.AssertRejected("row header changed");
    }

    [TestMethod]
    public void RejectsColumnSpansThatStillReachOutside()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "Data"));
        Biff12Record row2 = source.First(record => record.Type == XlsbExtractRecords.RowHeader && record.ReadUInt32(0) == 1);
        extraction.EditSheet("Data", records =>
        {
            records[records.FindIndex(record => record.Type == XlsbExtractRecords.RowHeader)] = row2;
            return records;
        });

        extraction.AssertRejected("row header changed");
    }

    [TestMethod]
    public void RejectsADimensionThatIsNotTheExtentOfTheCellsLeft()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        Biff12Record dimension = Records(extraction.Source, SheetUri(extraction.Source, "Data")).Single(record => record.Type == XlsbExtractRecords.SheetDimension);
        extraction.EditSheet("Data", records =>
        {
            records[records.FindIndex(record => record.Type == XlsbExtractRecords.SheetDimension)] = dimension;
            return records;
        });

        extraction.AssertRejected("dimension");
    }

    [TestMethod]
    public void RejectsADimensionMovedAfterTheCells()
    {
        // The worksheet grammar places BrtWsDim only before the cell table. The source's dimension
        // is moved to directly before the cells, so the records around them read the same in
        // order and only the side of the cell table differs.
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        Edit(extraction.Source, SheetUri(extraction.Source, "Data"), records => MoveDimension(records, XlsbExtractRecords.BeginSheetData, 0));
        extraction.EditSheet("Data", records => MoveDimension(records, XlsbExtractRecords.EndSheetData, 1));

        extraction.AssertRejected($"binary record {XlsbExtractRecords.SheetDimension} is missing or out of order");
    }

    [TestMethod]
    public void RejectsAKeptFormulaThatReadsOutsideTheRange()
    {
        // C3 is =A2+1.
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "Data"));
        Biff12Record c3 = source[CellIndex(source, "C3")];
        extraction.EditSheet("Data", records =>
        {
            records[CellIndex(records, "C3")] = c3;
            return records;
        });

        extraction.AssertRejected("reads something the output does not have", extraction.Changes with { FrozenFormulas = extraction.Changes.FrozenFormulas - 1 });
    }

    [TestMethod]
    public void RejectsAKeptArrayFormulaThatReachesOutsideTheRange()
    {
        // E10:G10 is {=B2:D2*2}; restore its anchor and range record.
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "Data"));
        int anchor = CellIndex(source, "E10");
        extraction.EditSheet("Data", records =>
        {
            int at = CellIndex(records, "E10");
            records[at] = source[anchor];
            records.Insert(at + 1, source[anchor + 1]);
            return records;
        });

        extraction.AssertRejected("covers cells outside the kept range", extraction.Changes with { FrozenFormulas = extraction.Changes.FrozenFormulas - 1 });
    }

    [TestMethod]
    public void RejectsADataTableKeptAfterAnotherReachedOutside()
    {
        // Both tables on What read row 2, outside B3:G6, so both were dropped.
        Extraction extraction = Extract("ExtractRange.xlsb", ["What"], "What", "B3:G6");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "What"));
        int table = source.FindIndex(record => record.Type == XlsbExtractRecords.DataTable);
        string before = CellReference(source, table - 1);
        extraction.EditSheet("What", records =>
        {
            records.Insert(CellIndex(records, before) + 1, source[table]);
            return records;
        });

        extraction.AssertRejected("keeps a data table", extraction.Changes with { FrozenFormulas = extraction.Changes.FrozenFormulas - 1 });
    }

    [TestMethod]
    public void RejectsADataTableKeptAfterAnotherWasDeletedWithoutFreezingAFormula()
    {
        // B2:C6 keeps the one-input table at C4:C6 whole, with its corner C3 and input B2, and
        // deletes the two-input table at F4:G5. No ordinary formula freezes, so only the deleted
        // table can require the kept one to go.
        Extraction extraction = Extract("ExtractRange.xlsb", ["What"], "What", "B2:C6");
        List<Biff12Record> source = Records(extraction.Source, SheetUri(extraction.Source, "What"));
        List<Biff12Record> output = Records(extraction.Output, SheetUri(extraction.Output, "What"));
        Assert.AreEqual(0, output.Count(record => record.Type == XlsbExtractRecords.DataTable));
        Assert.AreEqual(source[CellIndex(source, "C3")].Type, output[CellIndex(output, "C3")].Type);
        int table = source.FindIndex(record => record.Type == XlsbExtractRecords.DataTable && (record.Data[32] & 0x02) == 0);
        Assert.IsTrue(XlsbKeptRange.DataTableInside(source[table], CellArea.Parse("B2:C6")));
        string before = CellReference(source, table - 1);
        extraction.EditSheet("What", records =>
        {
            records.Insert(CellIndex(records, before) + 1, source[table]);
            return records;
        });

        extraction.AssertRejected("keeps a data table", extraction.Changes with { FrozenFormulas = extraction.Changes.FrozenFormulas - 1 });
    }

    [TestMethod]
    public void RejectsAMergedCellWhollyOutsideTheRange()
    {
        Extraction extraction = Extract("ExtractRangeContent.xlsb", ["Merge", "Other"], "Merge", "C3:F6");
        Biff12Record outside = Records(extraction.Source, SheetUri(extraction.Source, "Merge")).Last(record => record.Type == XlsbExtractRecords.MergeCell);
        extraction.EditSheet("Merge", records =>
        {
            records.Insert(records.FindIndex(record => record.Type == XlsbExtractRecords.EndMergeCells), outside);
            int begin = records.FindIndex(record => record.Type == XlsbExtractRecords.BeginMergeCells);
            records[begin] = new Biff12Record(XlsbExtractRecords.BeginMergeCells, [2, 0, 0, 0]);
            return records;
        });

        extraction.AssertRejected("has records the source does not");
    }

    [TestMethod]
    public void RejectsALostMergedCellInsideTheRange()
    {
        Extraction extraction = Extract("ExtractRangeContent.xlsb", ["Merge", "Other"], "Merge", "C3:F6");
        extraction.EditSheet("Merge", records => records.Where(record => record.Type is not (XlsbExtractRecords.BeginMergeCells or XlsbExtractRecords.MergeCell or XlsbExtractRecords.EndMergeCells)));

        extraction.AssertRejected("missing or out of order");
    }

    [TestMethod]
    public void RejectsAListThatMiscountsItsItems()
    {
        Extraction extraction = Extract("ExtractRangeContent.xlsb", ["Merge", "Other"], "Merge", "C3:F6");
        extraction.EditSheet("Merge", records =>
        {
            records[records.FindIndex(record => record.Type == XlsbExtractRecords.BeginMergeCells)] = new Biff12Record(XlsbExtractRecords.BeginMergeCells, [2, 0, 0, 0]);
            return records;
        });

        extraction.AssertRejected("does not count the items left");
    }

    [TestMethod]
    public void RejectsAConditionalFormatMovedOutsideTheRange()
    {
        Extraction extraction = Extract("ExtractRangeContent.xlsb", ["Cf", "Other"], "Cf", "C3:F6");
        extraction.EditSheet("Cf", records =>
        {
            // BrtBeginConditionalFormatting: ccf, fPivot, then the list, here one rectangle C3:D4.
            int at = records.FindIndex(record => record.Type == XlsbExtractRecords.BeginConditionalFormatting);
            byte[] data = (byte[])records[at].Data.Clone();
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(12), 6);
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(16), 7);
            records[at] = new Biff12Record(records[at].Type, data);
            return records;
        });

        extraction.AssertRejected("changed");
    }

    [TestMethod]
    public void RejectsAKeptRelationshipOfADroppedHyperlink()
    {
        Extraction extraction = Extract("ExtractRangeContent.xlsb", ["Link", "Other"], "Link", "C3:F6");
        string sheetUri = SheetUri(extraction.Output, "Link");
        using (Package package = Package.Open(extraction.Output, FileMode.Open, FileAccess.ReadWrite))
        {
            package.GetPart(new Uri(sheetUri, UriKind.Relative)).CreateRelationship(
                new Uri("https://example.com/outside", UriKind.Absolute),
                TargetMode.External,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                "rId3");
        }

        extraction.AssertRejected("hyperlink wholly outside");
    }

    [TestMethod]
    public void RejectsAPivotCacheThatReadsOutsideTheRange()
    {
        // Other!A1:K8 holds the cache source J1:K3; move the source to J20:K22 in both workbooks,
        // so the parts still match but the output's cache reads outside.
        Extraction extraction = Extract("ExtractRangeContent.xlsb", ["Pivot", "Other"], "Other", "A1:K8");
        foreach (string path in new[] { extraction.Source, extraction.Output })
        {
            Edit(path, "/xl/pivotCache/pivotCacheDefinition1.bin", records =>
            {
                int at = records.FindIndex(record => record.Type == XlsbExtractRecords.BeginPcdSRange);
                byte[] data = (byte[])records[at].Data.Clone();
                BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(data.Length - 16), 19);
                BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(data.Length - 12), 21);
                records[at] = new Biff12Record(records[at].Type, data);
                return records;
            });
        }

        extraction.AssertRejected("Other!J20:K22");
    }

    [TestMethod]
    public void RejectsContentALimitedSheetCannotHave()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");
        extraction.EditSheet("Data", records =>
        {
            records.InsertRange(records.FindIndex(record => record.Type == XlsbExtractRecords.EndSheetData) + 1, [new Biff12Record(505, [0, 0, 0, 0]), new Biff12Record(506, [])]);
            return records;
        });

        extraction.AssertRejected("cannot be read");
    }

    [TestMethod]
    public void RejectsOutputCheckedAgainstAnotherRange()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");

        Assert.ThrowsExactly<ExtractVerificationException>(() => extraction.Verify(new Dictionary<string, CellArea> { ["Data"] = CellArea.Parse("B2:E12") }));
    }

    [TestMethod]
    public void RejectsARangeForASheetTheOutputDoesNotKeep()
    {
        Extraction extraction = Extract("ExtractRange.xlsb", DataAndOther, "Data", "B2:F12");

        ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(
            () => extraction.Verify(new Dictionary<string, CellArea> { ["Data"] = CellArea.Parse("B2:F12"), ["Gone"] = CellArea.Parse("A1") }));

        StringAssert.Contains(exception.Message, "Gone");
    }

    private static List<Biff12Record> MoveDimension(List<Biff12Record> records, int type, int offset)
    {
        int at = records.FindIndex(record => record.Type == XlsbExtractRecords.SheetDimension);
        Biff12Record dimension = records[at];
        records.RemoveAt(at);
        records.Insert(records.FindIndex(record => record.Type == type) + offset, dimension);
        return records;
    }

    private static string CellReference(List<Biff12Record> records, int index)
    {
        uint row = records.Take(index + 1).Last(record => record.Type == XlsbExtractRecords.RowHeader).ReadUInt32(0);
        return Reference(row, records[index].ReadUInt32(0));
    }

    private Extraction Extract(string fixture, string[] sheets, string sheet, string area)
    {
        string source = Copy(fixture, testDirectory);
        Dictionary<string, CellArea> ranges = new() { [sheet] = CellArea.Parse(area) };
        SheetExtractionFileResult result = SheetExtractionEngine
            .ExtractAsync(new SheetExtractionRequest([source], Path.Combine(testDirectory, "out"), sheets) { KeptRanges = ranges })
            .GetAwaiter()
            .GetResult()
            .Files
            .Single();
        Assert.IsTrue(result.Succeeded, result.ErrorMessage);
        string output = Path.Combine(testDirectory, "Output.xlsb");
        File.Copy(result.OutputPath!, output);
        return new Extraction(source, output, sheets, ranges, result.Changes!);
    }

    private sealed record Extraction(string Source, string Output, string[] Sheets, Dictionary<string, CellArea> Ranges, SheetExtractionChanges Changes)
    {
        public SheetExtractionEngine.ExtractVerification Verify(IReadOnlyDictionary<string, CellArea>? ranges = null, SheetExtractionChanges? changes = null) =>
            XlsbExtractVerifier.Verify(Source, Output, Sheets, ranges ?? Ranges, keepVbaProject: false, changes ?? Changes, CancellationToken.None);

        public void EditSheet(string sheet, Func<List<Biff12Record>, IEnumerable<Biff12Record>> edit) => Edit(Output, SheetUri(Output, sheet), edit);

        public void AssertRejected(string messagePart, SheetExtractionChanges? changes = null)
        {
            ExtractVerificationException exception = Assert.ThrowsExactly<ExtractVerificationException>(() => Verify(changes: changes));
            StringAssert.Contains(exception.Message, messagePart);
        }
    }
}
