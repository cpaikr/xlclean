namespace XlClean.Core.Tests;

using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;

[TestClass]
public sealed class OpenXmlFormulaScannerTests
{
    [TestMethod]
    [DataRow("Data!A1*2", "Data")]
    [DataRow("SUM(Data!$A$1:$B$9)", "Data")]
    [DataRow("'My Sheet'!A1", "My Sheet")]
    [DataRow("'Bob''s'!A1", "Bob's")]
    [DataRow("'''Quoted'''!A1", "'Quoted'")]
    [DataRow("Data!A:A+Data!3:3", "Data")]
    [DataRow("Data!A1:Data!B2", "Data")]
    [DataRow("'시트 1'!A1", "시트 1")]
    [DataRow("Sheet.1!A1", "Sheet.1")]
    public void ReadsSheetPrefixes(string formula, string sheet)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.IsTrue(references.Sheets.Count > 0, formula);
        Assert.IsTrue(references.Sheets.All(span => span.First == sheet && span.Last is null), formula);
    }

    [TestMethod]
    [DataRow("SUM(Jan:Mar!A1)", "Jan", "Mar")]
    [DataRow("SUM('Jan 1:Mar 2'!A1:B2)", "Jan 1", "Mar 2")]
    public void ReadsThreeDimensionalSpans(string formula, string first, string last)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.AreEqual(new SheetSpan(first, last), references.Sheets.Single());
    }

    [TestMethod]
    [DataRow("[1]Other!A1")]
    [DataRow("'[2]Other Sheet'!A1")]
    [DataRow("[1]!Rate")]
    [DataRow("'C:\\Books\\[Other.xlsx]Data'!A1")]
    [DataRow("[Budget.xlsx]Data!A1")]
    [DataRow("[Book2]Data!A1:B2*2")]
    [DataRow("[1]'Sheet 1'!A1")]
    [DataRow("[Budget.xlsx]Data:Feb!A1")]
    [DataRow("[Budget.xlsx]!Rate")]
    public void MarksExternalReferences(string formula)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        Assert.IsFalse(references.IsUnreadable, formula);
        Assert.IsTrue(references.ReadsExternalWorkbook, formula);
        Assert.IsEmpty(references.Sheets, formula);
        Assert.IsEmpty(references.Names, formula);
    }

    [TestMethod]
    [DataRow("[0]Data!A1", "Data")]
    [DataRow("[0]'Sheet 1'!A1", "Sheet 1")]
    [DataRow("'[0]Sheet 1'!A1", "Sheet 1")]
    public void ThisWorkbookPrefixReadsALocalSheet(string formula, string sheet)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.IsFalse(references.ReadsExternalWorkbook, formula);
        Assert.AreEqual(new SheetSpan(sheet, null), references.Sheets.Single());
    }

    [TestMethod]
    public void ThisWorkbookPrefixQualifiesAWorkbookLevelName()
    {
        // The series text Excel writes for a workbook-level name (Excel 16, 2026-12-14).
        FormulaReferences references = OpenXmlFormulaScanner.Scan("[0]!Vals");

        AssertReadable(references);
        Assert.IsFalse(references.ReadsExternalWorkbook);
        Assert.IsEmpty(references.Sheets);
        Assert.AreEqual(new NameReference(null, "Vals", WorkbookLevel: true), references.Names.Single());
    }

    [TestMethod]
    [DataRow("#REF!+1")]
    [DataRow("IF(ISERROR(A1),#N/A,#DIV/0!)")]
    [DataRow("A1#")]
    [DataRow("{1,2;3,4}")]
    [DataRow("-1.5E+3+.5%")]
    [DataRow("TRUE*FALSE")]
    [DataRow("A1:XFD1048576")]
    [DataRow("$A$1 A1:B2")]
    [DataRow("A1@")]
    public void ReadsLiteralsAndLocalReferencesAsNothing(string formula)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.IsEmpty(references.Sheets, formula);
        Assert.IsFalse(references.ReadsExternalWorkbook, formula);
    }

    [TestMethod]
    public void IgnoresSheetLikeTextInsideStringLiterals()
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan("IF(A1=\"Gone!A1\",\"[1]x!A1 \"\"Gone!B2\"\"\",'Kept'!A1)");

        AssertReadable(references);
        Assert.AreEqual(new SheetSpan("Kept", null), references.Sheets.Single());
        Assert.IsFalse(references.ReadsExternalWorkbook);
    }

    [TestMethod]
    public void SeparatesNamesFunctionsAndCellReferences()
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan("SUM(Rate,A1,XFD1,_xlfn.XLOOKUP(Data!Total,B1:B2,C1:C2),XFE1)");

        AssertReadable(references);
        string[] names = [.. references.Names.Select(name => name.Sheet is null ? name.Name : $"{name.Sheet}!{name.Name}")];
        CollectionAssert.Contains(names, "Rate");
        CollectionAssert.Contains(names, "Data!Total");
        CollectionAssert.Contains(names, "XFE1");
        CollectionAssert.DoesNotContain(names, "A1");
        CollectionAssert.DoesNotContain(names, "XFD1");
        Assert.AreEqual(new SheetSpan("Data", null), references.Sheets.Single());
    }

    [TestMethod]
    [DataRow("Sales[Amount]", "Sales")]
    [DataRow("SUM(Sales[[#Totals],[Amount]])", "Sales")]
    [DataRow("Sales[@Amount]*2", "Sales")]
    [DataRow("Sales[[#This Row],[Odd']Name]]", "Sales")]
    public void ReadsStructuredReferenceTables(string formula, string table)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.AreEqual(table, references.Tables.Single());
    }

    [TestMethod]
    public void TablelessStructuredReferenceReadsNoTable()
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan("[@Amount]*2+[[#This Row],[Tax]]");

        AssertReadable(references);
        Assert.IsEmpty(references.Tables);
    }

    [TestMethod]
    [DataRow("MyFunc(1)", true)]
    [DataRow("1+myfunc(2,3)", true)]
    [DataRow("IFERROR(OtherFunc(1),7)", true)]
    [DataRow("_xludf.Old(1)", true, DisplayName = "_xludf. marks a user-defined function")]
    [DataRow("_xlfn.LET(_xlpm.f,1,_xlpm.f(2))", true, DisplayName = "A LAMBDA parameter called like a function")]
    [DataRow("Sheet1!MyFunc(1)", true, DisplayName = "Qualified by a sheet")]
    [DataRow("'My Sheet'!MyFunc(1)", true, DisplayName = "Qualified by a quoted sheet")]
    [DataRow("[0]!MyFunc(1)", true, DisplayName = "Qualified by this workbook")]
    [DataRow("SUM(_xlfn.ANCHORARRAY(B3))+MyFunc(1)", true, DisplayName = "Beside a spill reference")]
    [DataRow("SUM(1,2)+sum(3)", false)]
    [DataRow("CONVERT(1,\"m\",\"ft\")", false, DisplayName = "CONVERT, which the Ftab table omits")]
    [DataRow("GET.CELL(63,A1)", false)]
    [DataRow("_xlfn.XLOOKUP(1,{1},{2})", false)]
    [DataRow("_xlfn._xlws.SORT(A1:A3)", false)]
    [DataRow("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", false)]
    [DataRow("UdfName+1", false, DisplayName = "A name that is not called")]
    [DataRow("\"MyFunc(1)\"", false, DisplayName = "A string literal")]
    public void FlagsCallsToFunctionsExcelDoesNotDefine(string formula, bool userFunction)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        Assert.IsFalse(references.IsUnreadable, formula);
        Assert.AreEqual(userFunction, references.CallsUserFunction, formula);
    }

    [TestMethod]
    [DataRow("INDIRECT(\"Gone!A1\")")]
    [DataRow("indirect(A1)+1")]
    [DataRow("_xlfn.SUM(INDIRECT(A1))")]
    [DataRow("_xlfn.SHEET(Data!A1)")]
    [DataRow("SHEET()")]
    [DataRow("_xlfn.SHEETS()")]
    [DataRow("GET.WORKBOOK(1)")]
    [DataRow("GET.CELL(63,A1)")]
    [DataRow("EVALUATE(\"1+1\")")]
    [DataRow("TEXTREF(\"A1\")")]
    [DataRow("GET.DOCUMENT(1)")]
    [DataRow("NAMES()")]
    [DataRow("GET.DEF(\"Data!R1C1\")")]
    public void FlagsIndirect(string formula)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        Assert.IsFalse(references.IsUnreadable, formula);
        Assert.IsTrue(references.CallsIndirect, formula);
    }

    [TestMethod]
    [DataRow("A1&\"unterminated")]
    [DataRow("'Unterminated!A1")]
    [DataRow("Sales[Amount")]
    [DataRow("A1~B1")]
    [DataRow("1E")]
    [DataRow("'Sheet'A1")]
    public void UnreadableInputIsReportedAsUnreadable(string formula)
    {
        Assert.IsTrue(OpenXmlFormulaScanner.Scan(formula).IsUnreadable, formula);
    }

    [TestMethod]
    [DataRow("A1", true)]
    [DataRow("$XFD$1048576", true)]
    [DataRow("XFE1", false)]
    [DataRow("A1048577", false)]
    [DataRow("A0", false)]
    [DataRow("ABCD1", false)]
    public void RecognizesCellReferencesWithinGridBounds(string word, bool expected)
    {
        Assert.AreEqual(expected, OpenXmlFormulaScanner.IsCellReference(word));
    }

    [TestMethod]
    [DataRow("SUM(_xlfn.ANCHORARRAY(A1))", true)]
    [DataRow("ROWS(_xlfn.ANCHORARRAY(Keep!E1))", true)]
    [DataRow("SUM(A1#)", true)]
    [DataRow("SUM(Spill#)", true)]
    [DataRow("SUM(A1:A3)", false)]
    [DataRow("\"A1#\"", false)]
    public void MarksTheSpillOperator(string formula, bool expected)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.AreEqual(expected, references.UsesSpill, formula);
    }

    [TestMethod]
    [DataRow("!$A$1")]
    [DataRow("SUM(!$A$1:$B$2)")]
    [DataRow("!A:A")]
    [DataRow("!$3:$4")]
    [DataRow("OFFSET(!A1,0,1)")]
    public void DefinedNameMayReadTheSheetItIsUsedOn(string formula)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula, definedName: true);

        AssertReadable(references);
        Assert.IsEmpty(references.Sheets, formula);
        Assert.IsTrue(OpenXmlFormulaScanner.Scan(formula).IsUnreadable, formula);
    }

    [TestMethod]
    [DataRow("!Rate")]
    [DataRow("!")]
    [DataRow("!A")]
    public void DefinedNameReadsOnlyReferencesAfterABareSheetMark(string formula)
    {
        Assert.IsTrue(OpenXmlFormulaScanner.Scan(formula, definedName: true).IsUnreadable, formula);
    }

    [TestMethod]
    [DataRow("A1", "", "A1:A1", "rc:rc")]
    [DataRow("$B$2", "", "B2:B2", "--:--")]
    [DataRow("B$2:$C3", "", "B2:C3", "-c:r-")]
    [DataRow("SUM(Data!A1:C9)", "Data", "A1:C9", "rc:rc")]
    [DataRow("Data!C9:A1", "Data", "A1:C9", "rc:rc")]
    [DataRow("Data!$A:$C", "Data", "A1:C1048576", "--:--")]
    [DataRow("Data!A:C", "Data", "A1:C1048576", "-c:-c")]
    [DataRow("Data!$3:10", "Data", "A3:XFD10", "--:r-")]
    [DataRow("'My Sheet'!B2", "My Sheet", "B2:B2", "rc:rc")]
    [DataRow("Jan:Mar!$A$1", "Jan:Mar", "A1:A1", "--:--")]
    [DataRow("SUM('Jan 1:Mar 2'!A1:B2)", "Jan 1:Mar 2", "A1:B2", "rc:rc")]
    public void ReadsTheCellsOfAReference(string formula, string sheet, string cells, string relative)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        AreaReference area = references.Areas.Single();
        Assert.AreEqual(sheet, area.Sheet is null ? string.Empty : area.Sheet.Last is null ? area.Sheet.First : $"{area.Sheet.First}:{area.Sheet.Last}");
        CellArea bounds = new(
            Math.Min(area.First.Row, area.Last.Row),
            Math.Min(area.First.Column, area.Last.Column),
            Math.Max(area.First.Row, area.Last.Row),
            Math.Max(area.First.Column, area.Last.Column));
        Assert.AreEqual(cells, bounds.ToString());
        static string Flags(ReferenceCorner corner) => $"{(corner.RowRelative ? 'r' : '-')}{(corner.ColumnRelative ? 'c' : '-')}";
        Assert.AreEqual(relative, $"{Flags(area.First)}:{Flags(area.Last)}", formula);
        Assert.AreEqual(relative.Any(char.IsLetter), area.HasRelativeCoordinate);
    }

    [TestMethod]
    public void ReadsEveryReferenceOfAFormula()
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan("A1+Data!B2*SUM(C3:D4)+Rate+[1]Other!A1");

        Assert.AreEqual(3, references.Areas.Count, "A reference to another workbook places no cell of this one.");
        Assert.IsTrue(references.ReadsExternalWorkbook);
        Assert.IsFalse(references.ReachesPastArguments);
        Assert.IsFalse(references.UsesComputedRange);
    }

    [TestMethod]
    [DataRow("OFFSET(A1,1,1)")]
    [DataRow("SUM(offset(Data!A1,0,0,2,2))")]
    [DataRow("SUMIF($B$2:$B$12,\">0\",$C$10)")]
    [DataRow("_xlfn.AVERAGEIF(A1:A5,1,B1)", DisplayName = "AVERAGEIF with a future-function prefix")]
    [DataRow("AVERAGEIF(A1:A5,1,B1)")]
    [DataRow("LOOKUP(5,A1:A5,B1)")]
    [DataRow("CELL(\"row\")")]
    [DataRow("ABSREF(\"R[1]C[1]\",A1)")]
    [DataRow("ACTIVE.CELL()")]
    [DataRow("SELECTION()")]
    public void MarksAFunctionThatReachesPastItsArguments(string formula)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.IsTrue(references.ReachesPastArguments, formula);
    }

    [TestMethod]
    [DataRow("SUMIFS(C1:C5,B1:B5,\">0\")")]
    [DataRow("INDEX(A1:B5,2,2)")]
    [DataRow("VLOOKUP(1,A1:B5,2,FALSE)")]
    [DataRow("Cells+SUMIF_total", DisplayName = "names that merely contain a listed function's name")]
    public void OtherFunctionsDoNotReachPastTheirArguments(string formula) =>
        Assert.IsFalse(OpenXmlFormulaScanner.Scan(formula).ReachesPastArguments, formula);

    [TestMethod]
    [DataRow("SUM(A1:INDEX(B:B,3))")]
    [DataRow("SUM(INDEX(A:A,1):B5)")]
    [DataRow("SUM(Rate:B5)")]
    [DataRow("SUM(A1:B2:C3)")]
    [DataRow("SUM(Data!A1:Data!B2)")]
    public void MarksAComputedRange(string formula)
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);

        AssertReadable(references);
        Assert.IsTrue(references.UsesComputedRange, formula);
    }

    [TestMethod]
    [DataRow("SUM(A1:B2)")]
    [DataRow("Data!A:C")]
    [DataRow("IF(A1,1,2)")]
    [DataRow("\"a:b\"&A1")]
    public void AWrittenRangeIsNotComputed(string formula) =>
        Assert.IsFalse(OpenXmlFormulaScanner.Scan(formula).UsesComputedRange, formula);

    [TestMethod]
    public void DefinedNameReadsABareSheetMarkAsUnqualified()
    {
        FormulaReferences references = OpenXmlFormulaScanner.Scan("!$A$1:$B$2", definedName: true);

        AssertReadable(references);
        AreaReference area = references.Areas.Single();
        Assert.IsNull(area.Sheet);
        Assert.IsFalse(area.HasRelativeCoordinate);
    }

    private static void AssertReadable(FormulaReferences references) =>
        Assert.IsFalse(references.IsUnreadable, "The formula should be readable.");
}
