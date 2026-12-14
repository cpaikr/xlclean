namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using XlClean.Core.Profiles;
using static XlClean.Core.Tests.RuleSheetTestRows;
using static XlClean.Core.Tests.XlsbTestFiles;

/// <summary>Reading rule cells from both formats; what the rows mean is in <see cref="RuleSheetParserTests"/>.</summary>
[TestClass]
public sealed class RuleSheetReaderTests
{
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
    [DataRow("Profiles.xlsx")]
    [DataRow("Profiles.xlsb")]
    public void ReadsTheSheetExcelSaved(string fixture)
    {
        // Very hidden, with numbers in B1 and D8, rich text in A10, and notes and a formula past D.
        WorkbookRules rules = Read(Copy(fixture, testDirectory));

        Assert.AreEqual("Summary,Data,TF Check,_xlclean", string.Join(',', rules.Sheets.Select(sheet => sheet.Name)));
        Assert.AreEqual(
            "Client: Summary; Data!A1:B3; values 1 (); styles\n" +
            "internal: ; ; values 2 (TF)\n" +
            "plain: ; \n" +
            "macros: ; ; keep-vba\n" +
            "스타일: ; ; styles",
            string.Join('\n', rules.Profiles.Select(Describe)));
    }

    [TestMethod]
    public void ReadsEveryPlainCellTypeOfAnXlsx()
    {
        // Cells and rows without references, a shared string in runs with phonetic text, a saved
        // string, a number, and a Boolean.
        string input = SaveXlsx(
            $"""<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>1.0</v></c></row>""" +
            string.Concat("<row>", string.Concat(Headers.Split('|').Select(InlineCell)), "</row>") +
            $"""<row/><row>{InlineCell("p")}{InlineCell("extract")}{InlineCell("sheet")}<c><v>2024</v></c></row>""" +
            $"""<row r="7">{InlineCell("p")}{InlineCell("values")}{InlineCell("exclude")}<c t="b"><v>1</v></c></row>""" +
            $"""<row r="9"><c r="A9" t="str"><v>p</v></c><c r="B9" t="inlineStr"><is><t>styles</t></is></c><c r="C9" t="inlineStr"><is><t> </t></is></c><c r="D9"/></row>""");
        ExtractTestWorkbook.ReplacePart(
            input,
            ExtractTestWorkbook.SharedStringsUri,
            $"""<sst xmlns="{ExtractTestWorkbook.Main}" count="1" uniqueCount="1"><si><r><t>xl</t></r><r><rPr><b/></rPr><t>clean</t></r><rPh sb="0" eb="1"><t>note</t></rPh></si></sst>""");

        Assert.AreEqual("p: 2024; ; values 1 (TRUE); styles", Describe(Read(input).Profiles.Single()));
    }

    [TestMethod]
    [DataRow("""<c r="D3"><f>"Data"</f><v>1</v></c>""", "Cell D3 of the '_xlclean' sheet holds a formula; type the rule itself instead.")]
    [DataRow("""<c r="D3" t="str"><f t="array" ref="D3:E3">Data!A1</f><v>Data</v></c>""", "Cell D3 of the '_xlclean' sheet holds a formula; type the rule itself instead.")]
    [DataRow("""<c r="D3" t="e"><v>#N/A</v></c>""", "Cell D3 of the '_xlclean' sheet holds an error value.")]
    [DataRow("""<c r="D3" t="d"><v>2026-12-14</v></c>""", "Cell D3 of the '_xlclean' sheet has the cell type 'd'; type the rule as text or a plain number.")]
    public void AnXlsxCellThatIsNotALiteralFails(string cell, string expected)
    {
        string input = SaveXlsx(SheetData("p|extract|sheet").Replace("</row>", string.Empty, StringComparison.Ordinal)
            .Replace("""<row r="2">""", """</row><row r="2">""", StringComparison.Ordinal)
            .Replace("""<row r="3">""", """</row><row r="3">""", StringComparison.Ordinal) + cell + "</row>");

        AssertRuleFailure(expected, input);
    }

    [TestMethod]
    public void ARuleWithAnInvisibleCharacterFailsInBothFormats()
    {
        // Excel saves "client" and a line break as client_x000D_ and a line feed in .xlsx, and as it
        // is in .xlsb. Read as a name of its own, the rule would be left out of the profile client.
        string xlsx = SaveXlsx(SheetData("client|styles", "client_x000D_\n|extract|range|Data!A1"));
        string saved = SaveXlsx(SheetData("client|styles") + """<row r="4"><c r="A4" t="str"><v>client_x000d_</v></c></row>""");
        string xlsb = EditRule("A11", cell => [Cell(cell, XlsbFormulaCells.CellString, WideString("client\r\n"))]);
        const string problem = "of the '_xlclean' sheet holds a line break or another control character; type it again without one.";

        AssertRuleFailure($"Cell A4 {problem}", xlsx);
        AssertRuleFailure($"Cell A4 {problem}", saved);
        AssertRuleFailure($"Cell A11 {problem}", xlsb);
    }

    [TestMethod]
    public void AnXlsxEscapeIsReadAsTheCharacterItStandsFor()
    {
        string input = SaveXlsx(SheetData("a_x005F_x0041_|values|exclude|_x0054_F", "b|styles", "_x000D_|_x0020_"));

        Assert.AreEqual("a_x0041_: ; ; values 1 (TF)\nb: ; ; styles", string.Join('\n', Read(input).Profiles.Select(Describe)));
    }

    [TestMethod]
    [DataRow("""<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice><row r="4"/></mc:Choice></mc:AlternateContent>""", "mc:AlternateContent")]
    [DataRow("""<row r="4"><extLst/></row>""", "extLst")]
    [DataRow("""<row r="4"><c r="A4"><x:v xmlns:x="urn:x">p</x:v></c></row>""", "v")]
    [DataRow("""<row r="4"><c r="A4" t="inlineStr"><is><t>p</t><x:more xmlns:x="urn:x">q</x:more></is></c></row>""", "more")]
    [DataRow("""<row r="4"><c r="A4" t="inlineStr"><is><r><x:more xmlns:x="urn:x"/><t>p</t></r></is></c></row>""", "r")]
    public void XlsxContentThatCouldHideARuleFails(string content, string element)
    {
        string input = SaveXlsx(SheetData("p|values") + content);

        WorkbookFailureException exception = Assert.Throws<WorkbookFailureException>(() => Read(input));
        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, exception.Kind);
        Assert.AreEqual($"Sheet '_xlclean' has '{element}' among its rows and cells, where this tool reads the rules.", exception.Message);
    }

    [TestMethod]
    public void ACellWrittenTwiceIsAnInvalidWorkbook()
    {
        string xlsx = SaveXlsx(SheetData("p|values|exclude|TF") + """<row r="3"><c r="D3" t="str"><v>Other</v></c></row>""");
        string xlsb = EditRule("D11", cell => [cell, cell]);

        Assert.AreEqual("The '_xlclean' sheet has cell D3 twice.", Assert.Throws<InvalidDataException>(() => Read(xlsx)).Message);
        Assert.AreEqual("The '_xlclean' sheet has cell D11 twice.", Assert.Throws<InvalidDataException>(() => Read(xlsb)).Message);
    }

    [TestMethod]
    public void FormulasPastTheRuleColumnsAreIgnored()
    {
        string input = SaveXlsx(SheetData("p|values") + """<row r="9"><c r="E9"><f>A3</f><v>1</v></c><c r="F9" t="e"><v>#N/A</v></c></row>""");

        Assert.AreEqual("p: ; ; values 1 ()", Describe(Read(input).Profiles.Single()));
    }

    [TestMethod]
    [DataRow("Book.xlsx")]
    [DataRow("Book.xlsb")]
    public void AWorkbookWithoutTheSheetFails(string name)
    {
        string input;
        if (name.EndsWith(".xlsb", StringComparison.Ordinal))
        {
            input = Copy("ExtractMain.xlsb", testDirectory, name);
        }
        else
        {
            input = Path.Combine(testDirectory, name);
            new ExtractTestWorkbook().Sheet("xlclean", string.Empty).Save(input);
        }

        AssertRuleFailure("The workbook has no '_xlclean' sheet, so it has no profiles.", input);
    }

    [TestMethod]
    public void AChartSheetCannotHoldRules()
    {
        string input = Path.Combine(testDirectory, "Book.xlsx");
        new ExtractTestWorkbook().Sheet("Data", string.Empty).ChartSheet("_XlClean").Save(input);

        AssertRuleFailure("The '_xlclean' sheet is not a worksheet, so it cannot hold profiles.", input);
    }

    [TestMethod]
    public void ReadsEveryPlainCellRecordOfAnXlsb()
    {
        // Row 11 is macros|extract|keep-vba|yes.
        string input = EditRule("A11", cell => [Cell(cell, XlsbFormulaCells.CellString, WideString("p"))]);
        EditCell(input, "B11", cell => [Cell(cell, XlsbExtractRecords.CellRichString, [0, .. WideString("values")])]);
        EditCell(input, "C11", cell => [Cell(cell, XlsbFormulaCells.CellString, WideString("exclude"))]);
        Assert.AreEqual("p: ; ; values 1 (yes)", DescribeFourth(input));

        // 2024 and 0.5 as RkNumbers (an integer, then 50 / 100), 1.25 as a double, and a Boolean.
        EditCell(input, "D11", cell => [Cell(cell, XlsbFormulaCells.CellRk, UInt32((2024 << 2) | 2))]);
        Assert.AreEqual("p: ; ; values 1 (2024)", DescribeFourth(input));
        EditCell(input, "D11", cell => [Cell(cell, XlsbFormulaCells.CellRk, UInt32((50 << 2) | 3))]);
        Assert.AreEqual("p: ; ; values 1 (0.5)", DescribeFourth(input));
        EditCell(input, "D11", cell => [Cell(cell, XlsbFormulaCells.CellReal, BitConverter.GetBytes(1.25))]);
        Assert.AreEqual("p: ; ; values 1 (1.25)", DescribeFourth(input));
        EditCell(input, "D11", cell => [Cell(cell, XlsbFormulaCells.CellBoolean, [1])]);
        Assert.AreEqual("p: ; ; values 1 (TRUE)", DescribeFourth(input));

        string DescribeFourth(string path) => Describe(Read(path).Profiles[3]);
    }

    [TestMethod]
    public void ABlankXlsbCellIsBlank()
    {
        string input = EditRule("D11", cell => [Cell(cell, XlsbFormulaCells.CellBlank, [])]);

        AssertRuleFailure("Row 11 of the '_xlclean' sheet: option 'keep-vba' needs a value.", input);
    }

    [TestMethod]
    public void AnXlsbCellThatIsNotALiteralFails()
    {
        // The result, flags, and an empty formula: how every BIFF12 formula cell begins.
        byte[] formulaEnd = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        foreach ((int type, byte[] value) in new (int, byte[])[]
        {
            (XlsbFormulaCells.FormulaString, WideString("yes")),
            (XlsbFormulaCells.FormulaNumber, BitConverter.GetBytes(1.0)),
            (XlsbFormulaCells.FormulaBoolean, [1]),
            (XlsbFormulaCells.FormulaError, [0x2A]),
        })
        {
            string formula = EditRule("D11", cell => [Cell(cell, type, [.. value, .. formulaEnd])]);
            AssertRuleFailure("Cell D11 of the '_xlclean' sheet holds a formula; type the rule itself instead.", formula);
        }

        string error = EditRule("D11", cell => [Cell(cell, XlsbFormulaCells.CellError, [0x2A])]);
        AssertRuleFailure("Cell D11 of the '_xlclean' sheet holds an error value.", error);
    }

    [TestMethod]
    [DataRow(2u, false)]
    [DataRow(4u, true)]
    public void AnXlsbDataTableOverTheRuleColumnsIsAFormula(uint firstColumn, bool readable)
    {
        // A BrtTable starts with its result range: rows 11 to 12, from the given column to column 6.
        byte[] table = [.. UInt32(10), .. UInt32(11), .. UInt32(firstColumn), .. UInt32(6), .. new byte[17]];
        string input = EditRule("D11", cell => [cell, new Biff12Record(XlsbExtractRecords.DataTable, table)]);

        if (readable)
        {
            Assert.HasCount(5, Read(input).Profiles);
        }
        else
        {
            AssertRuleFailure("Cell C11 of the '_xlclean' sheet holds a formula; type the rule itself instead.", input);
        }
    }

    [TestMethod]
    public void AnUnknownXlsbRecordAmongTheCellsFails()
    {
        string input = EditRule("D11", cell => [cell, new Biff12Record(12000, [0, 0, 0, 0])]);

        WorkbookFailureException exception = Assert.Throws<WorkbookFailureException>(() => Read(input));
        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, exception.Kind);
        StringAssert.Contains(exception.Message, "Sheet '_xlclean' has binary record type 12000");
    }

    [TestMethod]
    public void AMissingSharedStringIsAnInvalidWorkbook()
    {
        string xlsx = SaveXlsx("""<row r="1"><c r="A1" t="s"><v>7</v></c></row>""");
        string xlsb = EditRule("D11", cell => [Cell(cell, XlsbExtractRecords.CellIsst, UInt32(9999))]);

        Assert.Throws<InvalidDataException>(() => Read(xlsx));
        Assert.Throws<InvalidDataException>(() => Read(xlsb));
    }

    private static WorkbookRules Read(string path) =>
        RuleSheetReader.Read(
            path,
            path.EndsWith(".xlsb", StringComparison.Ordinal) ? WorkbookFormat.Binary : WorkbookFormat.OpenXml,
            CancellationToken.None);

    private static string Describe(CleaningProfile profile) =>
        $"{profile.Name}: {string.Join(',', profile.Extract.Sheets)}; {string.Join(',', profile.Extract.Ranges.Select(range => $"{range.Sheet}!{range.Range}"))}" +
        (profile.Extract.KeepVbaProject ? "; keep-vba" : string.Empty) +
        (profile.Values is { } values ? $"; values {values.StartRow} ({string.Join(',', values.ExcludedSheetNamePatterns)})" : string.Empty) +
        (profile.CleansStyles ? "; styles" : string.Empty);

    private static void AssertRuleFailure(string expected, string path)
    {
        RuleSheetException exception = Assert.ThrowsExactly<RuleSheetException>(() => Read(path));

        Assert.AreEqual(expected, exception.Message);
    }

    private static string InlineCell(string text) => $"<c t=\"inlineStr\"><is><t>{text}</t></is></c>";

    private static byte[] UInt32(uint value)
    {
        byte[] bytes = new byte[sizeof(uint)];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        return bytes;
    }

    private static byte[] WideString(string text) => [.. UInt32((uint)text.Length), .. Encoding.Unicode.GetBytes(text)];

    private static Biff12Record Cell(Biff12Record place, int type, byte[] value) =>
        new(type, [.. place.Data.AsSpan(0, XlsbFormulaCells.CellLength), .. value]);

    private static void EditCell(string path, string reference, Func<Biff12Record, Biff12Record[]> edit) =>
        Edit(path, SheetUri(path, RuleSheet.Name), records =>
        {
            int index = CellIndex(records, reference);
            return [.. records.Take(index), .. edit(records[index]), .. records.Skip(index + 1)];
        });

    private string EditRule(string reference, Func<Biff12Record, Biff12Record[]> edit)
    {
        string path = Copy("Profiles.xlsb", testDirectory, $"{Guid.NewGuid():N}.xlsb");
        EditCell(path, reference, edit);
        return path;
    }

    private string SaveXlsx(string ruleSheetData)
    {
        string path = Path.Combine(testDirectory, $"{Guid.NewGuid():N}.xlsx");
        new ExtractTestWorkbook().Sheet("Data", string.Empty).Sheet("_xlclean", ruleSheetData).Strings("unused").Save(path);
        return path;
    }
}
