namespace XlClean.Core.Extract;

/// <summary>What sheet extraction does with a record type found in a kept sheet.</summary>
internal enum XlsbSheetRecordRole
{
    /// <summary>A record type this tool does not know; the file fails.</summary>
    Unknown,

    /// <summary>Holds no formula, sheet index, or name index; copied as read.</summary>
    FormulaFree,

    /// <summary>A formula cell: BrtFmlaString, BrtFmlaNum, BrtFmlaBool, BrtFmlaError.</summary>
    CellFormula,

    /// <summary>BrtShrFmla or BrtArrFmla: the formula of a shared or array range.</summary>
    RangeFormula,

    /// <summary>BrtTable: a what-if data table over the cells after it.</summary>
    DataTable,

    /// <summary>BrtCellIsst: a cell that holds a shared string.</summary>
    SharedStringCell,

    /// <summary>A formula outside the cells that extraction cannot freeze.</summary>
    Location,

    /// <summary>BrtHLink: a hyperlink whose location is reference text.</summary>
    Hyperlink,
}

/// <summary>A rectangle of cells, zero-based, as an UncheckedRfX (2.5.154) stores it.</summary>
internal readonly record struct XlsbCellRange(uint FirstRow, uint LastRow, uint FirstColumn, uint LastColumn)
{
    public bool Contains(uint row, uint column) =>
        row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;
}

/// <summary>
/// The record numbers ([MS-XLSB] 2.3.2) and layouts that .xlsb sheet extraction reads, and the
/// closed tables of record types it accepts in a kept sheet, a kept sheet's table part, and the
/// workbook part.
/// </summary>
/// <remarks>
/// <para>
/// A record type outside these tables fails the file: it might hold a formula, a sheet index, or
/// a name index that the output would leave pointing at the wrong thing. The formula-free sets
/// hold the record types desktop Excel wrote in the fixtures (see Fixtures/README.md) plus
/// common formatting, layout, and protection records whose pages in [MS-XLSB] 2.4 have no
/// formula, sheet, or name field. A formula-free type whose page starts with a future-record
/// header is copied only when that header declares nothing but what the page defines.
/// </para>
/// <para>
/// Formula layouts were taken from the record pages and confirmed against workbooks saved by
/// desktop Excel 16, except where a comment says "spec only".
/// </para>
/// </remarks>
internal static class XlsbExtractRecords
{
    public const int RowHeader = 0;
    public const int CellIsst = 7;
    public const int CellRichString = 62;
    public const int FrtBegin = 35;
    public const int FrtEnd = 36;
    public const int AlternateContentBegin = 37;
    public const int AlternateContentEnd = 38;
    public const int Name = 39;
    public const int CellMeta = 49;
    public const int ValueMeta = 50;
    public const int DataValidation = 64;
    public const int DataValidationList = 681;
    public const int BeginSheetData = 145;
    public const int EndSheetData = 146;
    public const int SheetDimension = 148;
    public const int BeginAutoFilter = 161;
    public const int EndAutoFilter = 162;
    public const int MergeCell = 176;
    public const int BeginMergeCells = 177;
    public const int EndMergeCells = 178;
    public const int BeginSortState = 530;
    public const int EndSortState = 531;
    public const int BeginSortCondition = 532;
    public const int BeginDataValidations = 573;
    public const int EndDataValidations = 574;
    public const int BeginConditionalFormatting = 461;
    public const int EndConditionalFormatting = 462;
    public const int RowDescent = 1024;
    public const int Sparkline = 1043;
    public const int BeginConditionalFormatting14 = 1046;
    public const int EndConditionalFormatting14 = 1047;
    public const int DataValidation14 = 1053;
    public const int BeginDataValidations14 = 1054;
    public const int BeginSparklineGroups = 1058;
    public const int EndSparklineGroups = 1059;
    public const int BeginConditionalFormattings = 1135;
    public const int EndConditionalFormattings = 1136;
    public const int EndDataValidations14 = 1154;
    public const int BeginPivotLocation = 314;
    public const int BeginComment = 635;
    public const int BundleSheet = 156;
    public const int CalcProp = XlsbFormulaCells.CalculationProperties;
    public const int BookView = 158;
    public const int BeginSst = 159;
    public const int SstItem = 19;
    public const int EndSst = 160;
    public const int BeginPivotCacheDef = 179;
    public const int BeginPcdField = 183;
    public const int BeginPcdSource = 185;
    public const int BeginPcdSRange = 187;
    public const int BeginPcdCalcItem = 245;
    public const int BeginSXView = 280;
    public const int BeginList = 343;
    public const int ListCalculatedColumnFormula = 351;
    public const int ListTotalsRowFormula = 352;
    public const int BeginExternals = 353;
    public const int EndExternals = 354;
    public const int SupBookSrc = 355;
    public const int SupSelf = 357;
    public const int SupSame = 358;
    public const int PlaceholderName = 361;
    public const int ExternSheet = 362;
    public const int BeginPivotCacheIds = 384;
    public const int EndPivotCacheIds = 385;
    public const int BeginPivotCacheId = 386;
    public const int EndPivotCacheId = 387;
    public const int UserBookView = 397;
    public const int ArrayFormula = 426;
    public const int SharedFormula = 427;
    public const int DataTable = 428;
    public const int BeginPcdCalcMem = 433;
    public const int BeginCFRule = 463;
    public const int Cfvo = 471;
    public const int HLink = 494;
    public const int BeginWebPubItems = 554;
    public const int EndWebPubItems = 555;
    public const int BeginWebPubItem = 556;
    public const int EndWebPubItem = 557;
    public const int BeginSXCondFmt = 558;
    public const int SupAddin = 667;
    public const int BeginPcdCalcMem14 = 1038;
    public const int BeginPcdCalcMemExt = 1137;
    public const int PcdCalcMem15 = 2060;
    public const int BeginDataModel = 2121;
    public const int Uid = 3072;

    /// <summary>Record types that start with an FRTHeader (2.5.61) and keep their formulas in it.</summary>
    /// <remarks>
    /// BrtBeginSparklineGroup, BrtSparkline, BrtBeginConditionalFormatting14, BrtBeginCFRule14,
    /// BrtCFVO14, BrtBeginDatabar14, BrtBeginIconSet14, BrtDVal14, BrtBeginDVals14, BrtColor14,
    /// BrtCFIcon, BrtBeginColorScale14. Confirmed for every type but BrtBeginIconSet14, BrtColor14,
    /// BrtCFIcon, and BrtBeginColorScale14 (spec only).
    /// </remarks>
    private static readonly HashSet<int> FutureRecordLocations =
        [1041, 1043, 1046, 1048, 1050, 1051, 1052, 1053, 1054, 1055, 1112, 1157];

    // Rows and cells; BrtFRTBegin/End, BrtACBegin/End and their uid; sheet properties, views,
    // dimensions, columns, merges, breaks, page setup, header and footer, margins, print options,
    // formatting info, differential formats, protection, phonetic info, drawing and legacy
    // drawing links, table part links, tab color, background picture, sheet calc properties,
    // ignored errors, and the record-group ends of conditional formats, data validations, and
    // sparklines. AutoFilter and sort records name only cells of the sheet. BrtDValList (2.4.358)
    // holds a list validation's items as one string whose grammar has only string constants, no
    // references (spec only: Excel 16 writes a literal list as a PtgStr formula in BrtDVal, and a
    // list over 255 characters as _xlfn._LONGTEXT, never this record).
    private static readonly HashSet<int> SheetFormulaFree =
    [
        0, 1, 2, 3, 4, 5, 6, 62, CellMeta, 50, 1024,
        FrtBegin, FrtEnd, AlternateContentBegin, AlternateContentEnd, Uid,
        60, 129, 130, 133, 134, 137, 138, 145, 146, 147, 148, 151, 152, 390, 391,
        176, 177, 178, 392, 393, 394, 395, 396, 476, 477, 478, 479, 480, 485, 1045,
        505, 506, 507, 535, 536, 537, 550, 551, 552, 562, 564, 660, 661, 662, 663, 678, 680,
        161, 162, 163, 164, 165, 166, 167, 168, 169, 170, 171, 172, 173, 174, 175, 1178, 1180,
        530, 531, 532, 533, 1152, 1153, 648, 649, 650, 1105, 1169, 1170,
        461, 462, 464, 465, 466, 467, 468, 469, 470, 1047, 1049, 1135, 1136, 1146, 1155, 1156, 1158,
        573, 574, 1154, 1042, 1056, 1057, 1058, 1059, DataValidationList,
    ];

    // The table part grammar (2.1.7.51) without query-table and XML-map records.
    private static readonly HashSet<int> TableFormulaFree =
    [
        FrtBegin, FrtEnd, AlternateContentBegin, AlternateContentEnd, Uid,
        BeginList, 344, 345, 346, 347, 348, 513,
        161, 162, 163, 164, 165, 166, 167, 168, 169, 170, 171, 172, 173, 174, 175, 1178, 1180,
        530, 531, 532, 533, 1152, 1153,
    ];

    // Records of the workbook part that hold no formula, sheet index, or name index. BrtBundleSh,
    // BrtName, the supporting-link records, BrtExternSheet, BrtBookView, BrtCalcProp, the pivot
    // cache id records, and the web-publish item group are handled by the transform.
    private static readonly HashSet<int> WorkbookFormulaFree =
    [
        FrtBegin, FrtEnd, AlternateContentBegin, AlternateContentEnd, Uid,
        128, 131, 132, 135, 136, 143, 144, 153, 155, BeginExternals, EndExternals, BeginPivotCacheIds, EndPivotCacheIds,
        EndPivotCacheId, 534, 548, 553, 664, 665, 666, 676, 677, 2071, 2091, 3073, 5095, 5096, 5097, 5135,
    ];

    private static readonly HashSet<int> WorkbookHandled =
    [
        Name, BundleSheet, CalcProp, BookView, SupBookSrc, SupSelf, SupSame, PlaceholderName, SupAddin, ExternSheet,
        BeginPivotCacheId, BeginWebPubItems,
    ];

    /// <summary>
    /// The formula-free record types whose page in [MS-XLSB] 2.4 starts with an FRTHeader
    /// (2.5.61) or an FRTBlank (2.5.55), and the header payloads (fRef 0x1, fSqref 0x2, fFormula
    /// 0x4) the page defines for them. Every other formula-free type was checked to have no such
    /// header: the pre-2010 records, and the 2010 group-end records, which have no fields.
    /// </summary>
    private static readonly Dictionary<int, uint> FormulaFreeFutureRecordHeaders = new()
    {
        // BrtCellIgnoreEC14 (2.4.323): one FRTSqref, the cells of this sheet whose errors are ignored.
        [1105] = 0x2,

        // BrtCFRuleExt (2.4.333), BrtCalcFeature (2.4.317), BrtWorkbookCompatibilityVersion
        // (2.4.872), BrtWorkBookPr15 (2.4.873): FRTBlank.
        [1146] = 0,
        [5097] = 0,
        [5135] = 0,
        [2091] = 0,
    };

    public static XlsbSheetRecordRole SheetRole(int type) =>
        type switch
        {
            >= XlsbFormulaCells.FormulaString and <= XlsbFormulaCells.FormulaError => XlsbSheetRecordRole.CellFormula,
            SharedFormula or ArrayFormula => XlsbSheetRecordRole.RangeFormula,
            DataTable => XlsbSheetRecordRole.DataTable,
            CellIsst => XlsbSheetRecordRole.SharedStringCell,
            BeginCFRule or Cfvo or DataValidation => XlsbSheetRecordRole.Location,
            HLink => XlsbSheetRecordRole.Hyperlink,
            _ when FutureRecordLocations.Contains(type) => XlsbSheetRecordRole.Location,
            _ when SheetFormulaFree.Contains(type) => XlsbSheetRecordRole.FormulaFree,
            _ => XlsbSheetRecordRole.Unknown,
        };

    public static bool IsTableRecord(int type) =>
        TableFormulaFree.Contains(type) || type is ListCalculatedColumnFormula or ListTotalsRowFormula;

    public static bool IsWorkbookRecord(int type) => WorkbookFormulaFree.Contains(type) || WorkbookHandled.Contains(type);

    public static ExtractFailureException UnknownRecord(int type, string part) =>
        ExtractFailureException.Unsupported(
            $"{part} has binary record type {type}, which this tool does not know; it may refer to sheets or names, so the workbook was not changed.");

    /// <summary>
    /// Fails the file when a formula-free record's future-record header declares references or
    /// formulas its page does not define: a later Excel may store them there, and this tool would
    /// copy them without reading them.
    /// </summary>
    /// <remarks>
    /// A record shorter than the four-byte header has no room for one, and so no payload: Excel 16
    /// writes BrtWorkBookPr15 as one byte (every fixture), although its page starts it with an
    /// FRTBlank.
    /// </remarks>
    /// <exception cref="ExtractFailureException">The header declares a payload this tool does not read.</exception>
    public static void RequireKnownFutureRecordHeader(Biff12Record record, string part)
    {
        if (!FormulaFreeFutureRecordHeaders.TryGetValue(record.Type, out uint defined) || record.Data.Length < sizeof(uint))
        {
            return;
        }

        uint undefined = record.ReadUInt32(0) & 0x7u & ~defined;
        if (undefined != 0)
        {
            string payload = string.Join(
                ", ",
                new[] { (0x1u, "references"), (0x2u, "range lists"), (0x4u, "formulas") }
                    .Where(flag => (undefined & flag.Item1) != 0)
                    .Select(flag => flag.Item2));
            throw ExtractFailureException.Unsupported(
                $"{part} has binary record type {record.Type}, whose future-record header declares {payload} this tool does not read; " +
                "they may refer to sheets or names, so the workbook was not changed.");
        }
    }

    /// <summary>What a location record is, for a failure message.</summary>
    public static string Describe(int type) =>
        type switch
        {
            DataValidation or 1053 or 1054 => "data validation",
            1041 or 1043 => "sparkline",
            HLink => "hyperlink",
            _ => "conditional format",
        };

    /// <summary>The cell formula of a BrtFmla* record, which ends the record.</summary>
    public static XlsbFormulaSpan CellFormula(Biff12Record record) =>
        RequireEnd(record, XlsbFormulaSpan.Read(record, XlsbFormulaCells.FormulaOffset(record)));

    /// <summary>
    /// The formula of BrtShrFmla (2.4.798: rfx 16, formula) or BrtArrFmla (2.4.6: rfx 16,
    /// flags 1, formula), which ends the record.
    /// </summary>
    public static XlsbFormulaSpan RangeFormula(Biff12Record record) =>
        RequireEnd(record, XlsbFormulaSpan.Read(record, record.Type == SharedFormula ? 16 : 17));

    /// <summary>The cells a BrtShrFmla or BrtArrFmla covers: its rfx (UncheckedRfX, 2.5.154).</summary>
    public static XlsbCellRange RangeBox(Biff12Record record)
    {
        record.RequireLength(16);
        return new XlsbCellRange(record.ReadUInt32(0), record.ReadUInt32(4), record.ReadUInt32(8), record.ReadUInt32(12));
    }

    /// <summary>
    /// Whether a BrtShrFmla or BrtArrFmla can belong to the formula cell it directly follows: a
    /// shared range covers that cell and an array range starts at it (PtgExp, 2.5.98.40).
    /// </summary>
    public static bool RangeBelongsTo(Biff12Record range, (uint Row, uint Column) anchor)
    {
        XlsbCellRange box = RangeBox(range);
        return range.Type == SharedFormula ? box.Contains(anchor.Row, anchor.Column) : (box.FirstRow, box.FirstColumn) == anchor;
    }

    /// <summary>BrtListCCFmla and BrtListTrFmla (2.4.706, 2.4.708): flags 1, ListParsedFormula.</summary>
    public static XlsbFormulaSpan TableColumnFormula(Biff12Record record) =>
        RequireEnd(record, XlsbFormulaSpan.Read(record, 1));

    /// <summary>The formulas of a location record, in record order.</summary>
    public static List<XlsbFormulaSpan> LocationFormulas(Biff12Record record)
    {
        List<XlsbFormulaSpan> formulas = [];
        switch (record.Type)
        {
            case BeginCFRule:
                {
                    // BrtBeginCFRule (2.4.23): cbFmla1..3 at 30, 34, 38; strParam at 42; then a
                    // CFParsedFormula for each non-zero cbFmla.
                    int offset = 42;
                    _ = record.ReadWideString(offset, out offset);
                    for (int index = 0; index < 3; index++)
                    {
                        if (record.ReadUInt32(30 + (4 * index)) != 0)
                        {
                            XlsbFormulaSpan span = XlsbFormulaSpan.Read(record, offset);
                            formulas.Add(span);
                            offset = span.End;
                        }
                    }

                    RequireEnd(record, offset);
                    break;
                }

            case Cfvo:
                {
                    // BrtCFVO (2.4.334): iType 4, numParam 8, fSaveGTE 4, fGTE 4, cbFmla 4, then a
                    // CFVOParsedFormula when cbFmla is not 0.
                    int offset = 24;
                    if (record.ReadUInt32(20) != 0)
                    {
                        XlsbFormulaSpan span = XlsbFormulaSpan.Read(record, offset);
                        formulas.Add(span);
                        offset = span.End;
                    }

                    RequireEnd(record, offset);
                    break;
                }

            case DataValidation:
                {
                    // BrtDVal (2.4.356): flags 4, sqrfx (UncheckedSqRfX), strErrorTitle, strError,
                    // strPromptTitle, strPrompt, formula1, formula2 (DValParsedFormula, cce may be 0).
                    int offset = SkipRectangles(record, 4);
                    for (int index = 0; index < 4; index++)
                    {
                        _ = record.ReadWideString(offset, out offset);
                    }

                    for (int index = 0; index < 2; index++)
                    {
                        XlsbFormulaSpan span = XlsbFormulaSpan.Read(record, offset);
                        formulas.Add(span);
                        offset = span.End;
                    }

                    RequireEnd(record, offset);
                    break;
                }

            default:
                if (!FutureRecordLocations.Contains(record.Type))
                {
                    throw new InvalidOperationException($"Record {record.Type} is not a formula location.");
                }

                _ = ReadFutureRecordHeader(record, 0, formulas);
                break;
        }

        return formulas;
    }

    /// <summary>
    /// Reads an FRTHeader (2.5.61): flags (fRef, fSqref, fFormula, fRelID), then FRTRefs
    /// (count, 20 bytes each), FRTSqrefs (count; each 4 flags and an UncheckedSqRfX), FRTFormulas
    /// (count; each 4 flags and an FRTParsedFormula), and FRTRelID (LPWideString), as flagged.
    /// </summary>
    /// <returns>The offset after the header.</returns>
    public static int ReadFutureRecordHeader(Biff12Record record, int offset, List<XlsbFormulaSpan> formulas)
    {
        uint flags = record.ReadUInt32(offset);
        offset += 4;
        if ((flags & ~0xFu) != 0)
        {
            throw new InvalidDataException($"Binary workbook record {record.Type} has reserved FRTHeader flags set.");
        }

        if ((flags & 0x1) != 0)
        {
            offset = Advance(record, offset + 4, record.ReadUInt32(offset), 20);
        }

        if ((flags & 0x2) != 0)
        {
            uint count = record.ReadUInt32(offset);
            offset += 4;
            for (uint index = 0; index < count; index++)
            {
                offset = SkipRectangles(record, offset + 4);
            }
        }

        if ((flags & 0x4) != 0)
        {
            uint count = record.ReadUInt32(offset);
            offset += 4;
            for (uint index = 0; index < count; index++)
            {
                XlsbFormulaSpan span = XlsbFormulaSpan.Read(record, offset + 4, futureRecordOrder: true);
                formulas.Add(span);
                offset = span.End;
            }
        }

        if ((flags & 0x8) != 0)
        {
            record.RequireLength(offset + 2);
            int characters = record.Data[offset] | (record.Data[offset + 1] << 8);
            offset += 2 + (2 * characters);
            record.RequireLength(offset);
        }

        return offset;
    }

    /// <summary>BrtHLink (2.4.693): rfx 16, relId (nullable), location, tooltip, display.</summary>
    /// <returns>
    /// The relationship id of the target, null or empty for none, and the location: with a target,
    /// a place in that target; without one, a reference or defined name in this workbook; empty
    /// for none.
    /// </returns>
    public static (string? RelationshipId, string Location) Hyperlink(Biff12Record record)
    {
        string? relationshipId = record.ReadWideString(16, out int offset);
        string location = record.ReadWideString(offset, out offset) ?? string.Empty;
        _ = record.ReadWideString(offset, out offset);
        _ = record.ReadWideString(offset, out offset);
        RequireEnd(record, offset);
        return (relationshipId, location);
    }

    /// <summary>Gets a value indicating whether a sheet record is a cell: BrtCellBlank to BrtFmlaError, or BrtCellRString.</summary>
    public static bool IsCell(int type) => type is (>= XlsbFormulaCells.CellBlank and <= XlsbFormulaCells.FormulaError) or CellRichString;

    /// <summary>The cells an RfX (2.5.152) at <paramref name="offset"/> covers: rwFirst, rwLast, colFirst, colLast, zero-based.</summary>
    /// <exception cref="InvalidDataException">The rectangle is reversed or outside the sheet.</exception>
    public static CellArea Rectangle(Biff12Record record, int offset)
    {
        record.RequireLength(offset + 16);
        uint firstRow = record.ReadUInt32(offset);
        uint lastRow = record.ReadUInt32(offset + 4);
        uint firstColumn = record.ReadUInt32(offset + 8);
        uint lastColumn = record.ReadUInt32(offset + 12);
        return firstRow <= lastRow && lastRow < CellArea.MaximumRow && firstColumn <= lastColumn && lastColumn < CellArea.MaximumColumn
            ? new CellArea((int)firstRow + 1, (int)firstColumn + 1, (int)lastRow + 1, (int)lastColumn + 1)
            : throw new InvalidDataException($"Binary workbook record {record.Type} has a cell rectangle outside the sheet.");
    }

    /// <summary>The cells an UncheckedSqRfX (2.5.156) at <paramref name="offset"/> lists: crfx (4), then crfx RfX.</summary>
    /// <exception cref="InvalidDataException">The list is empty, or a rectangle is reversed or outside the sheet.</exception>
    public static IReadOnlyList<CellArea> Rectangles(Biff12Record record, int offset)
    {
        int end = SkipRectangles(record, offset);
        CellArea[] areas = new CellArea[(end - offset - 4) / 16];
        for (int index = 0; index < areas.Length; index++)
        {
            areas[index] = Rectangle(record, offset + 4 + (16 * index));
        }

        return areas.Length > 0 ? areas : throw new InvalidDataException($"Binary workbook record {record.Type} has an empty cell list.");
    }

    /// <summary>The cells the FRTSqrefs of a record's FRTHeader (2.5.61) list, in order; empty when it has none.</summary>
    public static IReadOnlyList<CellArea> FutureRecordRectangles(Biff12Record record)
    {
        uint flags = record.ReadUInt32(0);
        int offset = 4;
        if ((flags & 0x1) != 0)
        {
            offset = Advance(record, offset + 4, record.ReadUInt32(offset), 20);
        }

        List<CellArea> areas = [];
        if ((flags & 0x2) != 0)
        {
            uint count = record.ReadUInt32(offset);
            offset += 4;
            for (uint index = 0; index < count; index++)
            {
                areas.AddRange(Rectangles(record, offset + 4));
                offset = SkipRectangles(record, offset + 4);
            }
        }

        return areas;
    }

    private static XlsbFormulaSpan RequireEnd(Biff12Record record, XlsbFormulaSpan span)
    {
        RequireEnd(record, span.End);
        return span;
    }

    private static void RequireEnd(Biff12Record record, int end)
    {
        if (end != record.Data.Length)
        {
            throw new InvalidDataException(
                $"Binary workbook record {record.Type} is {record.Data.Length} bytes, but its fields end at {end}.");
        }
    }

    // UncheckedSqRfX (2.5.156): crfx (4), then crfx 16-byte rectangles.
    private static int SkipRectangles(Biff12Record record, int offset) =>
        Advance(record, offset + 4, record.ReadUInt32(offset), 16);

    private static int Advance(Biff12Record record, int offset, uint count, int size)
    {
        long end = offset + ((long)count * size);
        if (end > record.Data.Length)
        {
            throw new InvalidDataException($"Binary workbook record {record.Type} has a count larger than the record.");
        }

        return (int)end;
    }
}
