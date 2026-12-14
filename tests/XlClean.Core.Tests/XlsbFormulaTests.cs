namespace XlClean.Core.Tests;

using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Extract;
using static XlClean.Core.Tests.XlsbTestFiles;

/// <summary>The .xlsb token walker, formula containers, and record tables.</summary>
[TestClass]
public sealed class XlsbFormulaTests
{
    // Classed operand tokens ([MS-XLSB] 2.5.98.16) and their lengths, ptg byte included.
    // ExtractFormulas' K: formulas that read only K2, and those that reach GET.DOCUMENT, NAMES, or GET.DEF.
    private static readonly string[] KeptCells = ["A1", "A2", "A3", "A4", "A5", "A6", "A7", "A12", "A14", "A23", "A24", "A25", "C1"];
    private static readonly string[] SheetSetCells = ["A10", "A21", "A22"];
    private static readonly byte[] Masks = [0xFF, 0x01, 0x80];

    private static readonly (int Base, int Length)[] ClassedTokens =
    [
        (0x00, 15), (0x01, 3), (0x02, 4), (0x03, 5), (0x04, 7), (0x05, 13), (0x06, 7), (0x07, 7), (0x08, 7), (0x09, 3),
        (0x0A, 7), (0x0B, 13), (0x0C, 7), (0x0D, 13), (0x19, 7), (0x1A, 9), (0x1B, 15), (0x1C, 9), (0x1D, 15),
    ];

    [TestMethod]
    public void EveryOperatorIsOneByte()
    {
        for (int ptg = 0x03; ptg <= 0x16; ptg++)
        {
            Assert.IsFalse(XlsbTokens.Walk(Hex($"1E0100 {ptg:X2} 1E0200")).IsUnreadable, ptg.ToString("X2", CultureInfo.InvariantCulture));
        }
    }

    [TestMethod]
    public void EveryClassedOperandHasItsLengthInEveryClass()
    {
        foreach ((int tokenBase, int length) in ClassedTokens)
        {
            foreach (int tokenClass in new[] { 0x20, 0x40, 0x60 })
            {
                // Zero fill: a wrong length lands on byte 0x00, which is no token, or runs past the end.
                byte[] rgce = new byte[length + 3];
                rgce[0] = (byte)(tokenBase | tokenClass);
                rgce[length] = 0x1E;
                string message = $"0x{rgce[0]:X2}";
                Assert.IsFalse(XlsbTokens.Walk(rgce).IsUnreadable, message);
                Assert.IsTrue(XlsbTokens.Walk(rgce.AsSpan(0, length - 1)).IsUnreadable, message);
            }
        }
    }

    [TestMethod]
    [DataRow("17 0200 41004200", DisplayName = "PtgStr")]
    [DataRow("1C07", DisplayName = "PtgErr")]
    [DataRow("1D01", DisplayName = "PtgBool")]
    [DataRow("1E0100", DisplayName = "PtgInt")]
    [DataRow("1F 000000000000F03F", DisplayName = "PtgNum")]
    [DataRow("1E0100 1901 0000", DisplayName = "PtgAttrSemi")]
    [DataRow("1E0100 1902 0300 1E0200", DisplayName = "PtgAttrIf")]
    [DataRow("1E0100 1904 0100 0600 0800 1E0200", DisplayName = "PtgAttrChoose")]
    [DataRow("1E0100 1908 0000", DisplayName = "PtgAttrGoto")]
    [DataRow("1E0100 1910 0000", DisplayName = "PtgAttrSum")]
    [DataRow("1E0100 1920 0000", DisplayName = "PtgAttrBaxcel")]
    [DataRow("1E0100 1921 0000", DisplayName = "PtgAttrBaxcel volatile")]
    [DataRow("1940 0001 1E0100", DisplayName = "PtgAttrSpace")]
    [DataRow("1941 0001 1E0100", DisplayName = "PtgAttrSpaceSemi")]
    [DataRow("1E0100 1980 0000", DisplayName = "PtgAttrIfError")]
    public void ConstantsAndAttributesAreRead(string hex) => Assert.IsFalse(XlsbTokens.Walk(Hex(hex)).IsUnreadable);

    [TestMethod]
    [DataRow("", DisplayName = "empty")]
    [DataRow("00", DisplayName = "0x00")]
    [DataRow("02 0000", DisplayName = "PtgTbl is not in XLSB")]
    [DataRow("2E 000000000000", DisplayName = "classed 0x0E")]
    [DataRow("38 000000000000", DisplayName = "classed 0x18")]
    [DataRow("80", DisplayName = "0x80")]
    [DataRow("1803 0000", DisplayName = "unknown eptg")]
    [DataRow("181D 00000000", DisplayName = "PtgSxName outside a pivot formula")]
    [DataRow("1903 0000", DisplayName = "unknown attribute")]
    [DataRow("17 0500 4100", DisplayName = "truncated PtgStr")]
    [DataRow("1E01", DisplayName = "truncated PtgInt")]
    [DataRow("1E0100 01 00000000", DisplayName = "PtgExp inside a formula")]
    [DataRow("22 01 0080", DisplayName = "macro command")]
    public void UnknownOrMalformedTokensMakeTheFormulaUnreadable(string hex) =>
        Assert.IsTrue(XlsbTokens.Walk(Hex(hex)).IsUnreadable);

    [TestMethod]
    public void LonePtgExpPointsAtItsAnchorRow()
    {
        XlsbTokens tokens = XlsbTokens.Walk(Hex("01 0B000000"));

        Assert.IsFalse(tokens.IsUnreadable);
        Assert.AreEqual(11u, tokens.SharedRow);
    }

    [TestMethod]
    public void AreaTokensReadTheirCornersAsWritten()
    {
        // PtgRefV B2, both coordinates relative; PtgRef $A$1:C$3, the last column relative;
        // PtgRef B:B, rows 0 to 0xFFFFF.
        XlsbTokens tokens = XlsbTokens.Walk(Hex("44 01000000 01C0 25 00000000 02000000 0000 0240 25 00000000 FFFF0F00 0140 0140"));

        Assert.IsFalse(tokens.IsUnreadable, tokens.UnreadableReason);
        Assert.HasCount(3, tokens.Areas);
        Assert.AreEqual(new XlsbAreaToken(null, new ReferenceCorner(2, 2, true, true), new ReferenceCorner(2, 2, true, true)), tokens.Areas[0]);
        Assert.AreEqual(new XlsbAreaToken(null, new ReferenceCorner(1, 1, false, false), new ReferenceCorner(3, 3, false, true)), tokens.Areas[1]);
        Assert.AreEqual(new XlsbAreaToken(null, new ReferenceCorner(1, 2, false, true), new ReferenceCorner(CellArea.MaximumRow, 2, false, true)), tokens.Areas[2]);
    }

    [TestMethod]
    public void OffsetTokensMoveFromTheirOrigin()
    {
        XlsbFormulaOrigin origin = new(3, 4, Offsets: true);

        // PtgRefN as Excel writes A1+1 shared from C1 (column offset -2), and a row offset of -1
        // (0x000FFFFF) with a fixed column D.
        XlsbTokens shared = XlsbTokens.Walk(Hex("4C 00000000 FEFF 4C FFFF0F00 0380"), origin);
        Assert.AreEqual(new ReferenceCorner(3, 2, true, true), shared.Areas[0].First);
        Assert.AreEqual(new ReferenceCorner(2, 4, true, false), shared.Areas[1].First);

        // PtgArea3d in a formula that stores offsets, as in a conditional format: one row and one
        // column up and left of the origin; the same token read as written from a cell.
        Assert.AreEqual(new ReferenceCorner(2, 3, true, true), XlsbTokens.Walk(Hex("5A 0000 FFFF0F00 FFFF"), origin).Areas[0].First);
        Assert.AreEqual(
            new ReferenceCorner(CellArea.MaximumRow, CellArea.MaximumColumn, true, true),
            XlsbTokens.Walk(Hex("5A 0000 FFFF0F00 FFFF"), new XlsbFormulaOrigin(3, 4)).Areas[0].First);
    }

    [TestMethod]
    public void APlainRelativeTokenWhereOffsetsAreStoredIsReadBothWays()
    {
        XlsbTokens tokens = XlsbTokens.Walk(Hex("44 01000000 01C0"), new XlsbFormulaOrigin(5, 5, Offsets: true));

        Assert.HasCount(2, tokens.Areas);
        Assert.AreEqual(new ReferenceCorner(2, 2, true, true), tokens.Areas[0].First);
        Assert.AreEqual(new ReferenceCorner(6, 6, true, true), tokens.Areas[1].First);
    }

    [TestMethod]
    public void ARelativeThreeDTokenInASharedFormulaIsReadBothWays()
    {
        // PtgRef3d with row 1 and column 1, both relative, in a shared formula anchored at E5.
        XlsbTokens tokens = XlsbTokens.Walk(Hex("5A 0000 01000000 01C0"), new XlsbFormulaOrigin(5, 5, Offsets: true, Shared: true));

        Assert.HasCount(2, tokens.Areas);
        Assert.AreEqual(new ReferenceCorner(6, 6, true, true), tokens.Areas[0].First);
        Assert.AreEqual(new ReferenceCorner(2, 2, true, true), tokens.Areas[1].First);
    }

    [TestMethod]
    [DataRow("4C 00000000 00C0", null, DisplayName = "offset without an origin")]
    [DataRow("4C 00001000 00C0", 1, DisplayName = "row offset whose upper bits do not extend its sign")]
    [DataRow("24 00001000 0000", 1, DisplayName = "fixed row past the sheet")]
    public void ACoordinateThatCannotBePlacedIsUnknown(string hex, int? originRow)
    {
        XlsbTokens tokens = XlsbTokens.Walk(Hex(hex), originRow is int row ? new XlsbFormulaOrigin(row, 1, Offsets: true) : null);

        Assert.IsFalse(tokens.IsUnreadable, tokens.UnreadableReason);
        Assert.AreEqual(XlsbTokens.UnknownCoordinate, tokens.Areas[0].First.Row);
    }

    [TestMethod]
    public void OffsetAndRangeOperatorsAreReported()
    {
        // OFFSET(A1,0,0) through PtgFuncVar; A1:B2 joined by PtgRange.
        XlsbTokens offset = XlsbTokens.Walk(Hex("24 00000000 0000 1E0000 1E0000 42 03 4E00"));
        XlsbTokens range = XlsbTokens.Walk(Hex("24 00000000 0000 24 01000000 0100 11"));

        Assert.IsTrue(offset.ReachesPastArguments);
        Assert.IsFalse(offset.UsesComputedRange);
        Assert.IsTrue(range.UsesComputedRange);
        Assert.IsFalse(range.ReachesPastArguments);
    }

    // The Ftab numbers as [MS-XLSB] 2.5.98.10 (updated 2026-11-18) gives them, written out here so
    // the shared list is checked against the spec rather than against itself.
    [TestMethod]
    [DataRow("LOOKUP", 0x001C)]
    [DataRow("OFFSET", 0x004E)]
    [DataRow("ABSREF", 0x004F)]
    [DataRow("ACTIVE.CELL", 0x005E)]
    [DataRow("SELECTION", 0x005F)]
    [DataRow("CELL", 0x007D)]
    [DataRow("SUMIF", 0x0159)]
    [DataRow("AVERAGEIF", 0x01E3)]
    public void AFunctionThatReachesPastItsArgumentsIsReportedInBothCallForms(string name, int iftab)
    {
        Assert.AreEqual(iftab, ExcelFunctionNames.ReachingPastArguments[name]);
        byte low = (byte)iftab;
        byte high = (byte)(iftab >> 8);

        // PtgFunc (value class) with iftab; PtgFuncVar (reference class) with cparams 1 and tab.
        XlsbTokens fixedArity = XlsbTokens.Walk([0x41, low, high]);
        XlsbTokens variableArity = XlsbTokens.Walk([0x1E, 0x00, 0x00, 0x22, 0x01, low, high]);

        Assert.IsTrue(fixedArity.ReachesPastArguments, name);
        Assert.IsTrue(variableArity.ReachesPastArguments, name);
    }

    [TestMethod]
    public void ListedFunctionsAreTheOnlyOnesReachingPastArguments()
    {
        Assert.HasCount(8, ExcelFunctionNames.ReachingPastArguments);

        // SUM (0x0004) through PtgFuncVar, INDEX (0x001D) through PtgFuncVar, SUMIFS (0x01E2).
        Assert.IsFalse(XlsbTokens.Walk(Hex("1E0000 42 01 0400")).ReachesPastArguments);
        Assert.IsFalse(XlsbTokens.Walk(Hex("1E0000 1E0000 02 02 1D00")).ReachesPastArguments);
        Assert.IsFalse(XlsbTokens.Walk(Hex("1E0000 1E0000 1E0000 42 03 E201")).ReachesPastArguments);
    }

    [TestMethod]
    public void SheetTokensReportTheirIxti()
    {
        // PtgRef3d, PtgArea3d, PtgRefErr3d, PtgAreaErr3d, then PtgList (ixti 7, table 9).
        XlsbTokens tokens = XlsbTokens.Walk(Hex(
            "3A 0100 000000000000 5B 0200 000000000000000000000000 3C 0300 000000000000 7D 0400 000000000000000000000000 " +
            "1819 0700 0000 09000000 0000 0000"));

        Assert.IsFalse(tokens.IsUnreadable);
        Assert.AreEqual(
            "1@1 2@10 3@25 4@34 7@50#9",
            string.Join(" ", tokens.Sheets.Select(token => $"{token.Ixti}@{token.Offset}{(token.ListId is { } list ? $"#{list}" : string.Empty)}")));
    }

    [TestMethod]
    public void NameTokensReportTheirIndexAndRenumberInPlace()
    {
        byte[] rgce = Hex("23 07000000 39 0600 0B000000 03");
        XlsbTokens tokens = XlsbTokens.Walk(rgce);

        Assert.AreEqual("7@1 11@8x6", string.Join(" ", tokens.Names.Select(token => $"{token.NameIndex}@{token.Offset}{(token.Ixti is { } ixti ? $"x{ixti}" : string.Empty)}")));
        tokens.RenumberNames(rgce, token => token.NameIndex - 1);
        CollectionAssert.AreEqual(Hex("23 06000000 39 0600 0A000000 03"), rgce);
    }

    [TestMethod]
    [DataRow("21 9400", true, DisplayName = "PtgFunc INDIRECT")]
    [DataRow("22 01 9400", true, DisplayName = "PtgFuncVar INDIRECT")]
    [DataRow("22 01 9300", true, DisplayName = "TEXTREF")]
    [DataRow("22 01 B900", true, DisplayName = "GET.CELL")]
    [DataRow("22 01 0101", true, DisplayName = "EVALUATE")]
    [DataRow("22 01 0C01", true, DisplayName = "GET.WORKBOOK")]
    [DataRow("22 02 BC00", true, DisplayName = "GET.DOCUMENT")]
    [DataRow("22 00 7A00", true, DisplayName = "NAMES")]
    [DataRow("22 01 9100", true, DisplayName = "GET.DEF")]
    [DataRow("22 01 0800", false, DisplayName = "IF")]
    [DataRow("41 0700", false, DisplayName = "PtgFunc MAX")]
    public void SheetDependentFunctionsAreReported(string call, bool sheetDependent) =>
        Assert.AreEqual(sheetDependent, XlsbTokens.Walk(Hex("1E0100 " + call)).CallsSheetDependentFunction);

    [TestMethod]
    [DataRow("23 05000000 1E0100 42 02 FF00", 1, DisplayName = "=MyFunc(1) as Excel 16 writes it")]
    [DataRow("1E0100 23 05000000 1E0200 1E0300 42 03 FF00 03", 1, DisplayName = "=1+MyFunc(2,3)")]
    [DataRow("23 02000000 23 05000000 1E0100 43 05000000 1E0100 03 42 04 FF00", 1, DisplayName = "=LET(x,1,x+1)")]
    [DataRow("21 FF00", 1, DisplayName = "PtgFunc 0x00FF, malformed, still counts")]
    [DataRow("1E0100 41 0700", 0, DisplayName = "PtgFunc MAX")]
    [DataRow("1E0100 22 01 0800", 0, DisplayName = "PtgFuncVar IF")]
    public void CallsByNameAreCounted(string rgce, int calls) =>
        Assert.AreEqual(calls, XlsbTokens.Walk(Hex(rgce)).NameCalls);

    [TestMethod]
    public void FormulaContainersAreReadInBothOrders()
    {
        Biff12Record cell = new(1, Hex("FF 03000000 1E0100 02000000 AAAA"));
        Biff12Record future = new(1, Hex("03000000 02000000 1E0100 AAAA"));

        Assert.AreEqual(new XlsbFormulaSpan(5, 3, 12, 2, 14), XlsbFormulaSpan.Read(cell, 1));
        Assert.AreEqual(new XlsbFormulaSpan(8, 3, 11, 2, 13), XlsbFormulaSpan.Read(future, 0, futureRecordOrder: true));
        Assert.ThrowsExactly<InvalidDataException>(() => XlsbFormulaSpan.Read(new Biff12Record(1, Hex("FF000000 1E")), 0));
        Assert.ThrowsExactly<InvalidDataException>(() => XlsbFormulaSpan.Read(new Biff12Record(1, Hex("01000000 1E 09000000")), 0));
    }

    [TestMethod]
    public void FutureRecordHeaderSkipsRefsSqrefsAndRelIdAndFindsFormulas()
    {
        // fRef, fSqref, fFormula, fRelID: one ref, one sqref of one rectangle, one formula, "rI".
        Biff12Record record = new(1048, Hex(
            "0F000000 01000000 " + new string('0', 40) + " 01000000 00000000 01000000 " + new string('0', 32) +
            " 01000000 00000000 03000000 00000000 1E0100 0200 72004900"));
        List<XlsbFormulaSpan> formulas = [];

        int end = XlsbExtractRecords.ReadFutureRecordHeader(record, 0, formulas);

        Assert.AreEqual(record.Data.Length, end);
        Assert.HasCount(1, formulas);
        Assert.IsFalse(XlsbTokens.Walk(formulas[0].Tokens(record)).IsUnreadable);
        Assert.ThrowsExactly<InvalidDataException>(() => XlsbExtractRecords.ReadFutureRecordHeader(new Biff12Record(1048, Hex("10000000")), 0, []));
    }

    [TestMethod]
    [DataRow(9, "CellFormula")]
    [DataRow(427, "RangeFormula")]
    [DataRow(426, "RangeFormula")]
    [DataRow(428, "DataTable")]
    [DataRow(7, "SharedStringCell")]
    [DataRow(463, "Location")]
    [DataRow(471, "Location")]
    [DataRow(64, "Location")]
    [DataRow(1048, "Location")]
    [DataRow(1053, "Location")]
    [DataRow(1043, "Location")]
    [DataRow(494, "Hyperlink")]
    [DataRow(0, "FormulaFree")]
    [DataRow(1024, "FormulaFree")]
    [DataRow(638, "Unknown")]
    [DataRow(495, "Unknown")]
    [DataRow(999, "Unknown")]
    public void SheetRecordTypesHaveOneRole(int type, string role) => Assert.AreEqual(role, XlsbExtractRecords.SheetRole(type).ToString());

    [TestMethod]
    public void WorkbookAndTableRecordTablesAreClosed()
    {
        Assert.IsTrue(XlsbExtractRecords.IsWorkbookRecord(XlsbExtractRecords.Name));
        Assert.IsTrue(XlsbExtractRecords.IsWorkbookRecord(2071));
        Assert.IsFalse(XlsbExtractRecords.IsWorkbookRecord(XlsbExtractRecords.BeginDataModel));
        Assert.IsFalse(XlsbExtractRecords.IsWorkbookRecord(397));
        Assert.IsTrue(XlsbExtractRecords.IsTableRecord(XlsbExtractRecords.ListTotalsRowFormula));
        Assert.IsFalse(XlsbExtractRecords.IsTableRecord(349));
    }

    [TestMethod]
    [DataRow("ExtractMain.xlsb")]
    [DataRow("ExtractLocations.xlsb")]
    [DataRow("ExtractExternal.xlsb")]
    [DataRow("ExtractFormulas.xlsb")]
    public void EveryRecordExcelWroteIsKnownAndEveryFormulaWalks(string fixture)
    {
        string directory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(directory);
        try
        {
            string path = Copy(fixture, directory);
            int formulas = 0;
            foreach (string sheet in SheetNames(path))
            {
                foreach (Biff12Record record in Records(path, SheetUri(path, sheet)))
                {
                    List<XlsbFormulaSpan> spans = XlsbExtractRecords.SheetRole(record.Type) switch
                    {
                        XlsbSheetRecordRole.Unknown => throw new AssertFailedException($"Record {record.Type} is unknown."),
                        XlsbSheetRecordRole.CellFormula => [XlsbExtractRecords.CellFormula(record)],
                        XlsbSheetRecordRole.RangeFormula => [XlsbExtractRecords.RangeFormula(record)],
                        XlsbSheetRecordRole.Location => XlsbExtractRecords.LocationFormulas(record),
                        _ => [],
                    };
                    foreach (XlsbFormulaSpan span in spans.Where(span => span.RgceLength > 0))
                    {
                        formulas++;
                        Assert.IsFalse(XlsbTokens.Walk(span.Tokens(record)).IsUnreadable, $"{sheet}: record {record.Type}");
                    }
                }
            }

            Assert.IsTrue(formulas >= 4, $"{formulas} formulas");
            Assert.IsTrue(Records(path, WorkbookUri).All(record => XlsbExtractRecords.IsWorkbookRecord(record.Type)));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    public void ReferencesResolveSheetsTablesAndSameWorkbookNames()
    {
        string directory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(directory);
        try
        {
            string path = Copy("ExtractMain.xlsb", directory);
            Dictionary<string, Biff12Record> summary = Cells(path, "Summary");
            Workbook(path, workbook =>
            {
                // =SUM(Data:Calc!A1)
                FormulaReferences span = workbook.References(Tokens(summary["A3"]));
                Assert.AreEqual("Data:Calc", string.Join(",", span.Sheets.Select(sheet => $"{sheet.First}:{sheet.Last}")));

                // =Data!LocalOnData is a PtgNameX through the workbook-level Xti.
                FormulaReferences local = workbook.References(Tokens(summary["A8"]));
                Assert.AreEqual("LocalOnData", workbook.Names[local.NameIndexes.Single()].Info.Name);

                // =SUM(DataTable[Amount])
                Assert.AreEqual("DataTable", workbook.References(Tokens(summary["A10"])).Tables.Single());

                // =SHEETS() calls the future-function name, which counts as INDIRECT.
                ExtractTaintModel model = workbook.CreateModel([]);
                Assert.IsTrue(model.Classify(workbook.References(Tokens(summary["A15"])), 1).CallsIndirect);
                Assert.IsTrue(workbook.References(XlsbTokens.Walk(Hex("3A 6300 000000000000"))).IsUnreadable);
                Assert.IsTrue(workbook.References(XlsbTokens.Walk(Hex("23 63000000"))).IsUnreadable);
                return 0;
            });
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    public void UserFunctionCallsResolveThroughTheirNames()
    {
        string directory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(directory);
        try
        {
            string path = Copy("ExtractUserFunctions.xlsb", directory);
            Dictionary<string, Biff12Record> keep = Cells(path, "Keep");
            Workbook(path, workbook =>
            {
                ExtractTaintModel removed = workbook.CreateModel([], userFunctionsRemoved: true);
                ExtractTaintModel kept = workbook.CreateModel([]);
                string[] calling = [.. keep
                    .Where(cell => cell.Value.Type is >= 8 and <= 11)
                    .Where(cell => removed.Classify(workbook.References(Tokens(cell.Value)), 0).CallsUserFunction)
                    .Select(cell => cell.Key)
                    .Order(StringComparer.Ordinal)];

                // MyFunc (A1, A2), UdfName's MyFunc (A3), MyFunc inside LET (A11, whose parameter
                // is an _xlpm. name) and beside a spill reference (A12, whose _xlfn.ANCHORARRAY is
                // a call of its own), and OtherFunc (A10); not XLOOKUP, SUM, CONVERT, LET, SEQUENCE,
                // or the plain references.
                Assert.AreEqual("A1,A10,A11,A12,A2,A3", string.Join(",", calling));
                Assert.IsFalse(keep.Values
                    .Where(cell => cell.Type is >= 8 and <= 11 && Tokens(cell).SharedRow is null)
                    .Any(cell => kept.Classify(workbook.References(Tokens(cell)), 0).Freezes));

                // Each call needs a future-function name of its own: one name for two calls fails closed.
                int xlookup = 1 + workbook.Names.ToList().FindIndex(name => name.Info.Name == "_xlfn.XLOOKUP");
                byte[] twoCalls = Hex($"23 {xlookup:X2}000000 1E0100 42 02 FF00 1E0100 42 02 FF00");
                Assert.IsTrue(workbook.References(XlsbTokens.Walk(twoCalls)).CallsUserFunction);
                return 0;
            });

            // A name with the _xlfn. prefix but without fFutureFunction (BrtName bit 17) is not a
            // future function, so =LET(x,1,x+1) then calls a function Excel does not define.
            Edit(path, WorkbookUri, records =>
            {
                foreach (Biff12Record record in records.Where(record => record.Type == 39 && XlsbExtractWorkbook.ReadName(record, 0).Name == "_xlfn.LET"))
                {
                    record.Data[2] &= 0xFD;
                }

                return records;
            });
            Workbook(path, workbook =>
            {
                Assert.IsTrue(workbook.References(Tokens(keep["A7"])).CallsUserFunction);
                return 0;
            });
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    public void ExcelSavedTokensHaveTheLengthsTheWalkerUses()
    {
        string directory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(directory);
        try
        {
            string path = Copy("ExtractFormulas.xlsb", directory);
            Dictionary<string, Biff12Record> k = Cells(path, "K");
            Workbook(path, workbook =>
            {
                ExtractTaintModel model = workbook.CreateModel([]);
                int position = workbook.Sheets.ToList().FindIndex(sheet => sheet.Name == "K");

                // A token of the wrong length would misread the K2 reference after it, or leave
                // bytes over and make the formula unreadable.
                foreach (string cell in KeptCells)
                {
                    FormulaReferences references = workbook.References(Tokens(k[cell]));
                    Assert.IsFalse(references.IsUnreadable, cell);
                    string sheets = string.Join(",", references.Sheets.Select(sheet => sheet.Last is null ? sheet.First : $"{sheet.First}:{sheet.Last}").Distinct());
                    Assert.AreEqual("K2", sheets, $"{cell}: {sheets}");
                    Assert.IsFalse(model.Classify(references, position).Freezes, cell);
                }

                // =BKeep+K2!Loc+ZKeep: K2's local name through a PtgNameX, then the two book names.
                Assert.AreEqual(
                    "BKeep,Loc,ZKeep",
                    string.Join(",", workbook.References(Tokens(k["A8"])).NameIndexes.Select(index => workbook.Names[index].Info.Name)));

                // GET.DOCUMENT, NAMES, and GET.DEF reach the cells through their names.
                foreach (string cell in SheetSetCells)
                {
                    Assert.IsTrue(model.Classify(workbook.References(Tokens(k[cell])), position).CallsIndirect, cell);
                }

                return 0;
            });
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    [DataRow("ExtractMain.xlsb")]
    [DataRow("ExtractLocations.xlsb")]
    [DataRow("ExtractExternal.xlsb")]
    [DataRow("ExtractFormulas.xlsb")]
    public void FlippedBytesInAFormulaWalkCleanlyOrMakeItUnreadable(string fixture)
    {
        string directory = Path.Combine(Path.GetTempPath(), "XlClean.Tests", Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture));
        Directory.CreateDirectory(directory);
        try
        {
            string path = Copy(fixture, directory);
            Workbook(path, workbook =>
            {
                // Sheet cells, ranges, and locations, then table column formulas and defined names.
                List<(string Part, Biff12Record Record, Func<Biff12Record, List<XlsbFormulaSpan>> Read)> formulas = [];
                foreach (string sheet in SheetNames(path))
                {
                    foreach (Biff12Record record in Records(path, SheetUri(path, sheet)))
                    {
                        Func<Biff12Record, List<XlsbFormulaSpan>>? read = XlsbExtractRecords.SheetRole(record.Type) switch
                        {
                            XlsbSheetRecordRole.CellFormula => candidate => [XlsbExtractRecords.CellFormula(candidate)],
                            XlsbSheetRecordRole.RangeFormula => candidate => [XlsbExtractRecords.RangeFormula(candidate)],
                            XlsbSheetRecordRole.Location => XlsbExtractRecords.LocationFormulas,
                            _ => null,
                        };
                        if (read is not null)
                        {
                            formulas.Add((sheet, record, read));
                        }
                    }
                }

                foreach (XlsbTable table in workbook.Tables)
                {
                    formulas.AddRange(Records(path, table.Part.Uri.OriginalString)
                        .Where(record => record.Type is XlsbExtractRecords.ListCalculatedColumnFormula or XlsbExtractRecords.ListTotalsRowFormula)
                        .Select(record => (table.DisplayName, record, (Func<Biff12Record, List<XlsbFormulaSpan>>)(candidate => [XlsbExtractRecords.TableColumnFormula(candidate)]))));
                }

                formulas.AddRange(Records(path, WorkbookUri)
                    .Where(record => record.Type == XlsbExtractRecords.Name)
                    .Select(record => ("workbook", record, (Func<Biff12Record, List<XlsbFormulaSpan>>)(candidate => [XlsbExtractWorkbook.ReadName(candidate, 0).Formula]))));

                int mutations = 0;
                foreach ((string part, Biff12Record record, Func<Biff12Record, List<XlsbFormulaSpan>> read) in formulas)
                {
                    // Every byte of the record, so cce and cb are hit as well as the tokens.
                    for (int offset = 0; offset < record.Data.Length; offset++)
                    {
                        foreach (byte mask in Masks)
                        {
                            byte[] data = (byte[])record.Data.Clone();
                            data[offset] ^= mask;
                            mutations++;
                            AssertWalksCleanlyOrUnreadable(workbook, new Biff12Record(record.Type, data), read, $"{part}: record {record.Type}, byte {offset}");
                        }
                    }
                }

                Assert.IsTrue(mutations > 100, $"{mutations} mutations");
                return 0;
            });
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [TestMethod]
    public void FutureRecordHeaderOfAFormulaFreeRecordMayNotDeclareWhatIsNotRead()
    {
        // BrtCellIgnoreEC14 declares a range list; BrtCFRuleExt has FRTBlank, which declares nothing.
        XlsbExtractRecords.RequireKnownFutureRecordHeader(new Biff12Record(1105, Hex("02000000 01000000")), "Sheet 'A'");
        XlsbExtractRecords.RequireKnownFutureRecordHeader(new Biff12Record(1146, Hex("00000000 01")), "Sheet 'A'");

        // Excel writes BrtWorkBookPr15 as one byte, shorter than any header.
        XlsbExtractRecords.RequireKnownFutureRecordHeader(new Biff12Record(2091, Hex("01")), "The workbook part");

        ExtractFailureException formula = Assert.ThrowsExactly<ExtractFailureException>(
            () => XlsbExtractRecords.RequireKnownFutureRecordHeader(new Biff12Record(1105, Hex("06000000 01000000")), "Sheet 'A'"));
        Assert.AreEqual(WorkbookFailureKind.UnsupportedWorkbookContent, formula.Kind);
        StringAssert.Contains(formula.Message, "Sheet 'A' has binary record type 1105");
        StringAssert.Contains(formula.Message, "formulas");
        ExtractFailureException reference = Assert.ThrowsExactly<ExtractFailureException>(
            () => XlsbExtractRecords.RequireKnownFutureRecordHeader(new Biff12Record(5097, Hex("01000000")), "The workbook part"));
        StringAssert.Contains(reference.Message, "references");
    }

    private static void AssertWalksCleanlyOrUnreadable(
        XlsbExtractWorkbook workbook,
        Biff12Record record,
        Func<Biff12Record, List<XlsbFormulaSpan>> read,
        string where)
    {
        List<XlsbFormulaSpan> spans;
        try
        {
            spans = read(record);
        }
        catch (InvalidDataException)
        {
            return;
        }

        foreach (XlsbFormulaSpan span in spans.Where(span => span.RgceLength > 0))
        {
            byte[] rgce = span.Tokens(record).ToArray();
            XlsbTokens tokens;
            try
            {
                tokens = XlsbTokens.Walk(rgce);
                if (tokens.IsUnreadable)
                {
                    continue;
                }

                _ = workbook.References(tokens);
            }
            catch (InvalidDataException)
            {
                continue;
            }

            foreach (XlsbNameToken name in tokens.Names)
            {
                Assert.IsTrue(name.Offset >= 0 && name.Offset + 4 <= rgce.Length, where);
            }

            tokens.RenumberNames(rgce, token => token.NameIndex);
        }
    }

    private static byte[] Hex(string hex) => Convert.FromHexString(hex.Replace(" ", string.Empty, StringComparison.Ordinal));
}
