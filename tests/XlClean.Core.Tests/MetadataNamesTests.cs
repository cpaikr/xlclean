namespace XlClean.Core.Tests;

using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.XlsbTestFiles;

[TestClass]
public sealed class MetadataNamesTests
{
    private readonly string directory = Directory.CreateTempSubdirectory().FullName;

    [TestCleanup]
    public void Cleanup() => Directory.Delete(directory, recursive: true);

    [TestMethod]
    [DataRow("xlsx")]
    [DataRow("xlsm")]
    public void RemovesOnlyReportNames(string extension)
    {
        string path = Path.Combine(directory, $"Book.{extension}");
        new ExtractTestWorkbook()
            .Sheet("Sheet1", "")
            .Names("""
                <definedName name="WrN.Secret" localSheetId="0">123</definedName>
                <definedName name="other.wrn.Secret">321</definedName>
                """)
            .Save(path);
        Assert.AreEqual((1, false), MetadataNames.Clean(path, CancellationToken.None));
        string workbook = ExtractTestWorkbook.ReadPart(path, ExtractTestWorkbook.WorkbookUri);
        Assert.DoesNotContain("WrN.Secret", workbook);
        Assert.Contains("other.wrn.Secret", workbook);
    }

    [TestMethod]
    public void RejectsRetainedFormulaReferencingReportName()
    {
        string path = Path.Combine(directory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Sheet1", """<row r="1"><c r="A1"><f>WrN.Secret</f><v>123</v></c></row>""")
            .Names("""<definedName name="wrn.Secret">123</definedName>""")
            .Save(path);
        Assert.Throws<ExtractFailureException>(() => MetadataNames.Clean(path, CancellationToken.None));
    }

    [TestMethod]
    public void RejectsConditionalThresholdUsingReportName()
    {
        string path = Path.Combine(directory, "Book.xlsx");
        new ExtractTestWorkbook()
            .Sheet("Sheet1", "", """<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="formula" val="wrn.limit"/></dataBar></cfRule></conditionalFormatting>""")
            .Names("""<definedName name="wrn.limit">123</definedName>""")
            .Save(path);
        Assert.Throws<ExtractFailureException>(() => MetadataNames.Clean(path, CancellationToken.None));
    }

    [TestMethod]
    public void RemovesOnlyBinarySavePathGroup()
    {
        string path = Copy("ExtractUserFunctions.xlsb", directory);
        int[] before = [.. Records(path, WorkbookUri).Select(record => record.Type)];
        Edit(path, WorkbookUri, records =>
        {
            records.InsertRange(2, [
                new Biff12Record(37, [1, 0, 15, 0, 0, 0]),
                new Biff12Record(2071, [3, 0, 0, 0, .. Encoding.Unicode.GetBytes(@"C:\")]),
                new Biff12Record(38, []),
            ]);
            return records;
        });
        Assert.AreEqual((0, true), MetadataNames.Clean(path, CancellationToken.None));
        CollectionAssert.AreEqual(before, Records(path, WorkbookUri).Select(record => record.Type).ToArray());
    }

    [TestMethod]
    public void RemovingBinaryNameRenumbersRemainingNameTokens()
    {
        string path = Copy("ExtractUserFunctions.xlsb", directory);
        string[] before = DefinedNames(path);
        Edit(path, WorkbookUri, records =>
        {
            int last = records.FindLastIndex(record => record.Type == XlsbExtractRecords.Name);
            // Two workbook-scoped names with PtgInt definitions, both after the fixture's names.
            static Biff12Record Constant(string name) => new(XlsbExtractRecords.Name,
            [
                0, 0, 0, 0, 0, 255, 255, 255, 255, 5, 0, 0, 0, .. Encoding.Unicode.GetBytes(name),
                3, 0, 0, 0, 0x1E, 1, 0, 0, 0, 0, 0, 255, 255, 255, 255,
            ]);
            records.InsertRange(last + 1, [Constant("wrn.X"), Constant("Total")]);
            return records;
        });
        // Point A3 at Total, which must shift when the preceding wrn.X is removed.
        string sheet = SheetUri(path, "Keep");
        Edit(path, sheet, records =>
        {
            Biff12Record cell = records[CellIndex(records, "A3")];
            XlsbFormulaSpan span = XlsbExtractRecords.CellFormula(cell);
            Tokens(cell).RenumberNames(cell.Data.AsSpan(span.RgceOffset, span.RgceLength), _ => (uint)before.Length + 2);
            return records;
        });
        uint original = Tokens(Cells(path, "Keep")["A3"]).Names[0].NameIndex;
        Assert.AreEqual((1, false), MetadataNames.Clean(path, CancellationToken.None));
        CollectionAssert.AreEqual(before.Append("Total").ToArray(), DefinedNames(path));
        Assert.AreEqual(original - 1, Tokens(Cells(path, "Keep")["A3"]).Names[0].NameIndex);
    }
}
