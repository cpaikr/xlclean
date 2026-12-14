namespace XlClean.Core.Tests;

using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;

[TestClass]
public sealed class CellAreaTests
{
    [TestMethod]
    [DataRow("A1", 1, 1, 1, 1)]
    [DataRow("b3", 3, 2, 3, 2)]
    [DataRow("A1:F200", 1, 1, 200, 6)]
    [DataRow("F200:A1", 1, 1, 200, 6)]
    [DataRow("C1:A9", 1, 1, 9, 3)]
    [DataRow("A:C", 1, 1, CellArea.MaximumRow, 3)]
    [DataRow("C:A", 1, 1, CellArea.MaximumRow, 3)]
    [DataRow("1:10", 1, 1, 10, CellArea.MaximumColumn)]
    [DataRow("10:1", 1, 1, 10, CellArea.MaximumColumn)]
    [DataRow("XFD1048576", CellArea.MaximumRow, CellArea.MaximumColumn, CellArea.MaximumRow, CellArea.MaximumColumn)]
    [DataRow("AA10:ab12", 10, 27, 12, 28)]
    public void ParsesAreas(string text, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        CellArea area = CellArea.Parse(text);

        Assert.AreEqual(new CellArea(firstRow, firstColumn, lastRow, lastColumn), area);
    }

    [TestMethod]
    [DataRow("")]
    [DataRow(" ")]
    [DataRow("$A$1")]
    [DataRow("A$1")]
    [DataRow("A0")]
    [DataRow("A01")]
    [DataRow("XFE1")]
    [DataRow("A1048577")]
    [DataRow("A1:")]
    [DataRow(":A1")]
    [DataRow("A1:B2:C3")]
    [DataRow("A:1")]
    [DataRow("A1:C")]
    [DataRow("1")]
    [DataRow("A")]
    [DataRow("A1 ")]
    [DataRow("Data!A1")]
    [DataRow("R1C1")]
    [DataRow("0:3")]
    public void RejectsWhatIsNotAnArea(string text)
    {
        Assert.IsFalse(CellArea.TryParse(text, out CellArea? area), text);
        Assert.IsNull(area);
        Assert.ThrowsExactly<FormatException>(() => CellArea.Parse(text));
    }

    [TestMethod]
    public void TryParseRejectsNull() => Assert.IsFalse(CellArea.TryParse(null, out _));

    [TestMethod]
    [DataRow("a1", "A1:A1")]
    [DataRow("C9:B2", "B2:C9")]
    [DataRow("A:C", "A1:C1048576")]
    [DataRow("3:7", "A3:XFD7")]
    public void FormatsAsTwoCorners(string text, string expected) => Assert.AreEqual(expected, CellArea.Parse(text).ToString());

    [TestMethod]
    public void ConstructorRejectsInvalidAreas()
    {
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => new CellArea(0, 1, 1, 1));
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => new CellArea(1, 1, 1, CellArea.MaximumColumn + 1));
        Assert.ThrowsExactly<ArgumentException>(() => new CellArea(2, 1, 1, 1));
        Assert.ThrowsExactly<ArgumentException>(() => new CellArea(1, 2, 1, 1));
    }

    [TestMethod]
    public void ComparesAreas()
    {
        CellArea range = CellArea.Parse("B2:D5");

        Assert.IsTrue(range.Contains(2, 2));
        Assert.IsTrue(range.Contains(5, 4));
        Assert.IsFalse(range.Contains(1, 2));
        Assert.IsFalse(range.Contains(2, 5));
        Assert.IsTrue(range.Contains(CellArea.Parse("C3:D5")));
        Assert.IsFalse(range.Contains(CellArea.Parse("C3:E5")));
        Assert.IsTrue(range.Intersects(CellArea.Parse("D5:F9")));
        Assert.IsFalse(range.Intersects(CellArea.Parse("E1:F9")));
        Assert.AreEqual(CellArea.Parse("A1:D5"), range.Union(CellArea.Parse("A1")));
    }

    [TestMethod]
    [DataRow(1, "A")]
    [DataRow(26, "Z")]
    [DataRow(27, "AA")]
    [DataRow(702, "ZZ")]
    [DataRow(703, "AAA")]
    [DataRow(CellArea.MaximumColumn, "XFD")]
    public void NamesColumns(int column, string name) => Assert.AreEqual(name, CellArea.ColumnName(column));
}
