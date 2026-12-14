namespace XlClean.Core.Extract;

using System.Buffers.Binary;

/// <summary>Where one formula sits inside a record: its token stream and its extra data.</summary>
/// <param name="RgceOffset">Offset of the first token in the record.</param>
/// <param name="RgceLength">The cce field: the byte length of the token stream.</param>
/// <param name="ExtraOffset">Offset of the rgcb extra data in the record.</param>
/// <param name="ExtraLength">The cb field: the byte length of the extra data.</param>
/// <param name="End">Offset just after the formula.</param>
internal readonly record struct XlsbFormulaSpan(int RgceOffset, int RgceLength, int ExtraOffset, int ExtraLength, int End)
{
    /// <summary>
    /// Reads a formula container. Every ParsedFormula of [MS-XLSB] 2.5.98 is cce (4), rgce, cb (4),
    /// rgcb, except FRTParsedFormula (2.5.98.9), which is cce, cb, rgce, rgcb. Both orders were
    /// confirmed against Excel output (cell formulas, and BrtBeginCFRule14 and BrtDVal14).
    /// </summary>
    public static XlsbFormulaSpan Read(Biff12Record record, int offset, bool futureRecordOrder = false)
    {
        int cce = Length(record, offset);
        if (futureRecordOrder)
        {
            int cbFirst = Length(record, offset + 4);
            int rgce = offset + 8;
            record.RequireLength(rgce + cce + cbFirst);
            return new XlsbFormulaSpan(rgce, cce, rgce + cce, cbFirst, rgce + cce + cbFirst);
        }

        int extraLengthOffset = offset + 4 + cce;
        int cb = Length(record, extraLengthOffset);
        int extra = extraLengthOffset + 4;
        record.RequireLength(extra + cb);
        return new XlsbFormulaSpan(offset + 4, cce, extra, cb, extra + cb);
    }

    public ReadOnlySpan<byte> Tokens(Biff12Record record) => record.Data.AsSpan(RgceOffset, RgceLength);

    public ReadOnlySpan<byte> Extra(Biff12Record record) => record.Data.AsSpan(ExtraOffset, ExtraLength);

    private static int Length(Biff12Record record, int offset)
    {
        if (offset < 0)
        {
            throw new InvalidDataException($"Binary workbook record {record.Type} has a formula outside the record.");
        }

        uint value = record.ReadUInt32(offset);
        return value <= (uint)(record.Data.Length - offset)
            ? (int)value
            : throw new InvalidDataException($"Binary workbook record {record.Type} has a formula longer than the record.");
    }
}

/// <summary>A token that names a sheet through the BrtExternSheet array.</summary>
/// <param name="Offset">Offset of the 2-byte ixti field in the token stream.</param>
/// <param name="Ixti">The index into BrtExternSheet.rgXti.</param>
/// <param name="ListId">For PtgList, the idList of the table; null for 3-D references.</param>
internal readonly record struct XlsbSheetToken(int Offset, int Ixti, uint? ListId);

/// <summary>A token that names a defined name by its one-based position.</summary>
/// <param name="Offset">Offset of the 4-byte nameindex field in the token stream.</param>
/// <param name="NameIndex">The one-based index.</param>
/// <param name="Ixti">For PtgNameX, the index into BrtExternSheet.rgXti; null for PtgName.</param>
internal readonly record struct XlsbNameToken(int Offset, uint NameIndex, int? Ixti);

/// <summary>A cell, area, column, or row token and the rectangle it covers.</summary>
/// <param name="Ixti">For the 3-D forms, the index into BrtExternSheet.rgXti; null for the formula's own sheet.</param>
internal sealed record XlsbAreaToken(int? Ixti, ReferenceCorner First, ReferenceCorner Last);

/// <summary>Where a formula is used, which decides what its relative coordinates mean.</summary>
/// <param name="Row">The one-based row of the cell the formula is written for.</param>
/// <param name="Column">The one-based column of that cell.</param>
/// <param name="Offsets">
/// The formula is a shared formula, or a conditional-format or validation formula, where the 3-D
/// tokens store a relative coordinate as an offset from that cell, as PtgRefN and PtgAreaN always
/// do (Excel 16, 2026-12-14: <c>=Other!B2&gt;0</c> on C3:D4 is PtgRef3d with row 0xFFFFF and column
/// 0x3FFF, both relative, which is −1 and −1). A plain PtgRef or PtgArea with a relative coordinate
/// in such a formula is not confirmed either way, so both readings are reported.
/// </param>
/// <param name="Shared">
/// The formula is a shared formula, whose 3-D tokens were not seen in a workbook Excel saved: a
/// relative coordinate in one is read both as an offset and as written.
/// </param>
internal readonly record struct XlsbFormulaOrigin(int Row, int Column, bool Offsets = false, bool Shared = false);

/// <summary>What the token walker found in one formula.</summary>
internal sealed class XlsbTokens
{
    /// <summary>
    /// A coordinate whose cell is not known. It stays below 1 after any shift a formula can have,
    /// so the taint model never finds it inside a kept range.
    /// </summary>
    public const int UnknownCoordinate = int.MinValue / 4;

    private XlsbTokens(
        IReadOnlyList<XlsbSheetToken> sheets,
        IReadOnlyList<XlsbNameToken> names,
        IReadOnlyList<XlsbAreaToken> areas,
        bool callsSheetDependentFunction,
        bool reachesPastArguments,
        bool usesComputedRange,
        int nameCalls,
        uint? sharedRow,
        string? unreadableReason)
    {
        Sheets = sheets;
        Names = names;
        Areas = areas;
        CallsSheetDependentFunction = callsSheetDependentFunction;
        ReachesPastArguments = reachesPastArguments;
        UsesComputedRange = usesComputedRange;
        NameCalls = nameCalls;
        SharedRow = sharedRow;
        UnreadableReason = unreadableReason;
    }

    /// <summary>
    /// Gets the cell, area, column, and row references with their one-based corners. A coordinate
    /// whose cell is not known, such as a relative offset without an origin or a row past the sheet,
    /// is reported as <see cref="UnknownCoordinate"/>, which no kept range contains under any shift.
    /// </summary>
    public IReadOnlyList<XlsbAreaToken> Areas { get; }

    /// <summary>
    /// Gets a value indicating whether the formula calls, by PtgFunc or PtgFuncVar, a function whose
    /// result or reads can reach cells outside its arguments (<see cref="ExcelFunctionNames.ReachingPastArguments"/>).
    /// </summary>
    public bool ReachesPastArguments { get; }

    /// <summary>
    /// Gets a value indicating whether the formula uses PtgRange (2.5.98.70), the range operator
    /// over computed operands; Excel writes a literal range as one PtgArea.
    /// </summary>
    public bool UsesComputedRange { get; }

    /// <summary>Gets the tokens that read a sheet through an Xti.</summary>
    public IReadOnlyList<XlsbSheetToken> Sheets { get; }

    /// <summary>Gets the tokens that use a defined or external name.</summary>
    public IReadOnlyList<XlsbNameToken> Names { get; }

    /// <summary>
    /// Gets a value indicating whether the formula calls INDIRECT or another function whose
    /// result depends on the set of sheets (TEXTREF, GET.CELL, GET.WORKBOOK, EVALUATE,
    /// GET.DOCUMENT, NAMES, GET.DEF).
    /// </summary>
    public bool CallsSheetDependentFunction { get; }

    /// <summary>
    /// Gets the number of calls to function 0x00FF of Ftab (2.5.98.10), a user-defined or future
    /// function. Excel pushes the function's name first, as a PtgName or PtgNameX, then the
    /// arguments, then a PtgFuncVar with tab 0x00FF and one more parameter than the arguments
    /// (Excel 16, 2026-12-14: <c>=MyFunc(1)</c> is PtgName, PtgInt, PtgFuncVar 2 0x00FF).
    /// </summary>
    public int NameCalls { get; }

    /// <summary>
    /// Gets the row of the anchor cell when the whole formula is one PtgExp (2.5.98.40): the cell
    /// whose formula record is directly followed by the BrtShrFmla or BrtArrFmla this formula
    /// shares. The anchor column is in the extra data.
    /// </summary>
    public uint? SharedRow { get; }

    /// <summary>Gets why the walker stopped, or null when every token was read.</summary>
    public string? UnreadableReason { get; }

    public bool IsUnreadable => UnreadableReason is not null;

    /// <summary>
    /// Walks a token stream ([MS-XLSB] 2.5.98.88 Rgce) knowing every token's length, from the Ptg
    /// table (2.5.98.16) and each token's page. An unknown token stops the walk and makes the
    /// formula unreadable; the caller freezes it or fails the file.
    /// </summary>
    /// <param name="rgce">The token stream.</param>
    /// <param name="origin">
    /// Where the formula is used; null when it has no cell of its own, as for a defined name, so
    /// its relative offsets cover no known cell.
    /// </param>
    public static XlsbTokens Walk(ReadOnlySpan<byte> rgce, XlsbFormulaOrigin? origin = null)
    {
        List<XlsbSheetToken> sheets = [];
        List<XlsbNameToken> names = [];
        List<XlsbAreaToken> areas = [];
        bool sheetDependent = false;
        bool reachesPastArguments = false;
        bool computedRange = false;
        int nameCalls = 0;

        XlsbTokens Unreadable(string reason) => new([], [], [], false, false, false, 0, null, reason);

        if (rgce.Length == 0)
        {
            return Unreadable("the formula is empty");
        }

        // PtgExp (2.5.98.40): ptg, row (4). The Rgce grammar allows it only as the whole formula.
        if (rgce[0] == 0x01)
        {
            return rgce.Length == 5
                ? new XlsbTokens([], [], [], false, false, false, 0, BinaryPrimitives.ReadUInt32LittleEndian(rgce[1..]), null)
                : Unreadable("a shared-formula token is not the whole formula");
        }

        int offset = 0;
        while (offset < rgce.Length)
        {
            byte ptg = rgce[offset];
            int length = TokenLength(rgce, offset);
            if (length <= 0 || offset + length > rgce.Length)
            {
                return Unreadable(length == 0 ? $"token 0x{ptg:X2} is unknown" : $"token 0x{ptg:X2} is truncated");
            }

            switch (ptg)
            {
                case 0x01:
                    return Unreadable("a shared-formula token is not the whole formula");

                case 0x18 when rgce[offset + 1] == 0x19:
                    // PtgList (2.5.98.52): ptg, eptg, ixti (2), flags (2), listIndex (4), colFirst, colLast.
                    sheets.Add(new XlsbSheetToken(
                        offset + 2,
                        BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 2)..]),
                        BinaryPrimitives.ReadUInt32LittleEndian(rgce[(offset + 6)..])));
                    break;

                case 0x18:
                    // PtgSxName names a pivot field and is valid only in pivot formulas.
                    return Unreadable("a pivot-field token is outside a pivot formula");

                case 0x11:
                    computedRange = true;
                    break;
            }

            if (ptg is >= 0x20 and < 0x80)
            {
                switch (ptg & 0x1F)
                {
                    case 0x01:
                        // PtgFunc (2.5.98.45): iftab (2). 0x00FF takes a variable number of
                        // parameters, so here it is malformed; it counts as a call by name all the
                        // same, which can only freeze more.
                        ushort iftab = BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 1)..]);
                        sheetDependent |= IsSheetDependent(iftab);
                        reachesPastArguments |= ExcelFunctionNames.ReachesPastArguments(iftab);
                        nameCalls += iftab == NameCall ? 1 : 0;
                        break;

                    case 0x02:
                        // PtgFuncVar (2.5.98.46): cparams (1), tab (15 bits), fCeFunc (1 bit).
                        ushort tab = BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 2)..]);
                        if ((tab & 0x8000) != 0)
                        {
                            return Unreadable("a macro command is called");
                        }

                        sheetDependent |= IsSheetDependent(tab);
                        reachesPastArguments |= ExcelFunctionNames.ReachesPastArguments(tab);
                        nameCalls += tab == NameCall ? 1 : 0;
                        break;

                    case 0x04 or 0x05:
                        // PtgRef (2.5.98.84), PtgArea (2.5.98.21): RgceLoc or RgceArea.
                        AddArea(areas, null, rgce[(offset + 1)..], ptg & 0x1F, offsetForm: false, origin);
                        break;

                    case 0x0C or 0x0D:
                        // PtgRefN (2.5.98.85), PtgAreaN (2.5.98.22): RgceLocRel or RgceAreaRel,
                        // whose relative coordinates are offsets from the cell the formula is used in.
                        AddArea(areas, null, rgce[(offset + 1)..], (ptg & 0x1F) - 0x08, offsetForm: true, origin);
                        break;

                    case 0x03:
                        // PtgName (2.5.98.60): nameindex (4), one-based into the BrtName records.
                        names.Add(new XlsbNameToken(offset + 1, BinaryPrimitives.ReadUInt32LittleEndian(rgce[(offset + 1)..]), null));
                        break;

                    case 0x19:
                        // PtgNameX (2.5.98.61): ixti (2), nameindex (4).
                        names.Add(new XlsbNameToken(
                            offset + 3,
                            BinaryPrimitives.ReadUInt32LittleEndian(rgce[(offset + 3)..]),
                            BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 1)..])));
                        break;

                    case 0x1A or 0x1B:
                        // PtgRef3d (2.5.98.87), PtgArea3d (2.5.98.23): ixti (2), then RgceLoc or
                        // RgceArea, or their offset forms in a formula that stores offsets.
                        ushort ixti = BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 1)..]);
                        sheets.Add(new XlsbSheetToken(offset + 1, ixti, null));
                        AddArea(areas, ixti, rgce[(offset + 3)..], (ptg & 0x1F) - 0x16, offsetForm: origin?.Offsets == true, origin);
                        if (origin is { Shared: true } shared)
                        {
                            AddArea(areas, ixti, rgce[(offset + 3)..], (ptg & 0x1F) - 0x16, offsetForm: false, shared with { Offsets = false });
                        }

                        break;

                    case 0x1C or 0x1D:
                        // PtgRefErr3d, PtgAreaErr3d: ixti (2) first; they read no cell.
                        sheets.Add(new XlsbSheetToken(offset + 1, BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 1)..]), null));
                        break;
                }
            }

            offset += length;
        }

        return new XlsbTokens(
            sheets.AsReadOnly(),
            names.AsReadOnly(),
            areas.AsReadOnly(),
            sheetDependent,
            reachesPastArguments,
            computedRange,
            nameCalls,
            null,
            null);
    }

    /// <summary>
    /// Writes new one-based indices into the name tokens <paramref name="renumber"/> maps, in
    /// place; a nameindex is always 4 bytes, so the formula keeps its length.
    /// </summary>
    public void RenumberNames(Span<byte> rgce, Func<XlsbNameToken, uint?> renumber)
    {
        foreach (XlsbNameToken name in Names)
        {
            if (renumber(name) is { } index)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(rgce[name.Offset..], index);
            }
        }
    }

    // Ftab (2.5.98.10): "user-defined function (UDF) or future function".
    private const int NameCall = 0x00FF;

    // RgceLoc's column field (2.5.97.90): col (14 bits), fColRel (bit 14), fRwRel (bit 15).
    private const int ColumnMask = 0x3FFF;
    private const int ColumnRelative = 0x4000;
    private const int RowRelative = 0x8000;

    /// <summary>
    /// Adds the rectangle of a PtgRef or PtgArea operand: RgceLoc (2.5.97.90, row 4, column 2) or
    /// RgceArea (2.5.97.89, rowFirst 4, rowLast 4, columnFirst 2, columnLast 2), or the offset forms
    /// RgceLocRel and RgceAreaRel, laid out the same.
    /// </summary>
    /// <param name="kind">0x04 for a cell, 0x05 for an area.</param>
    /// <param name="offsetForm">Relative coordinates are offsets from <paramref name="origin"/>.</param>
    private static void AddArea(List<XlsbAreaToken> areas, int? ixti, ReadOnlySpan<byte> operand, int kind, bool offsetForm, XlsbFormulaOrigin? origin)
    {
        (uint firstRow, uint lastRow, ushort firstColumn, ushort lastColumn) = kind == 0x04
            ? (BinaryPrimitives.ReadUInt32LittleEndian(operand), BinaryPrimitives.ReadUInt32LittleEndian(operand),
                BinaryPrimitives.ReadUInt16LittleEndian(operand[4..]), BinaryPrimitives.ReadUInt16LittleEndian(operand[4..]))
            : (BinaryPrimitives.ReadUInt32LittleEndian(operand), BinaryPrimitives.ReadUInt32LittleEndian(operand[4..]),
                BinaryPrimitives.ReadUInt16LittleEndian(operand[8..]), BinaryPrimitives.ReadUInt16LittleEndian(operand[10..]));

        areas.Add(new XlsbAreaToken(
            ixti,
            Corner(firstRow, firstColumn, offsetForm, origin),
            Corner(lastRow, lastColumn, offsetForm, origin)));

        // Where only the offset reading is confirmed, a plain token with a relative coordinate is
        // also read as an offset; both rectangles must then be inside.
        bool relative = ((firstColumn | lastColumn) & (ColumnRelative | RowRelative)) != 0;
        if (!offsetForm && origin?.Offsets == true && relative)
        {
            areas.Add(new XlsbAreaToken(
                ixti,
                Corner(firstRow, firstColumn, offsetForm: true, origin),
                Corner(lastRow, lastColumn, offsetForm: true, origin)));
        }
    }

    // A one-based corner. An absolute coordinate is zero-based in the token; a relative one in the
    // offset form is a signed offset, 20 bits for a row (Excel writes −1 as 0x000FFFFF) and
    // 14 bits for a column, from the origin. Anything else is an unknown coordinate.
    private static ReferenceCorner Corner(uint row, ushort column, bool offsetForm, XlsbFormulaOrigin? origin)
    {
        bool rowRelative = (column & RowRelative) != 0;
        bool columnRelative = (column & ColumnRelative) != 0;
        int columnValue = column & ColumnMask;

        int rowNumber;
        if (offsetForm && rowRelative)
        {
            // The offset is 20 bits wide; the twelve bits above must only extend its sign.
            int offset = (int)(row << 12) >> 12;
            rowNumber = origin is { } cell && (row >> 20 == 0 || row >> 20 == 0xFFF) ? cell.Row + offset : UnknownCoordinate;
        }
        else
        {
            rowNumber = row < CellArea.MaximumRow ? (int)row + 1 : UnknownCoordinate;
        }

        int columnNumber = offsetForm && columnRelative
            ? origin is { } at ? at.Column + ((columnValue << 18) >> 18) : UnknownCoordinate
            : columnValue + 1;
        return new ReferenceCorner(rowNumber, columnNumber, rowRelative, columnRelative);
    }

    // Ftab (2.5.98.10): NAMES 0x007A, GET.DEF 0x0091, TEXTREF 0x0093, INDIRECT 0x0094,
    // GET.CELL 0x00B9, GET.DOCUMENT 0x00BC, EVALUATE 0x0101, GET.WORKBOOK 0x010C. SHEET and SHEETS
    // are future functions, called through a defined name.
    private static bool IsSheetDependent(int iftab) =>
        iftab is 0x007A or 0x0091 or 0x0093 or 0x0094 or 0x00B9 or 0x00BC or 0x0101 or 0x010C;

    /// <returns>The token's length in bytes, or 0 when the token is unknown.</returns>
    private static int TokenLength(ReadOnlySpan<byte> rgce, int offset)
    {
        byte ptg = rgce[offset];
        switch (ptg)
        {
            // Binary and unary operators, PtgParen, PtgMissArg (2.5.98.16): one byte.
            case >= 0x03 and <= 0x16:
                return 1;

            // PtgStr (2.5.98.74): cch (2), then cch UTF-16 characters.
            case 0x17:
                return offset + 3 <= rgce.Length
                    ? 3 + (2 * BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 1)..]))
                    : -1;

            // 0x18 with eptg 0x19 is PtgList (14 bytes); with 0x1D, PtgSxName (6 bytes).
            case 0x18:
                return offset + 2 > rgce.Length
                    ? -1
                    : rgce[offset + 1] switch
                    {
                        0x19 => 14,
                        0x1D => 6,
                        _ => 0,
                    };

            // PtgAttr* (2.5.98.24 to 2.5.98.33): four bytes, except PtgAttrChoose, which adds
            // (cOffset + 1) 2-byte offsets.
            case 0x19:
                if (offset + 4 > rgce.Length)
                {
                    return -1;
                }

                return rgce[offset + 1] switch
                {
                    0x01 or 0x02 or 0x08 or 0x10 or 0x20 or 0x21 or 0x40 or 0x41 or 0x80 => 4,
                    0x04 => 4 + (2 * (BinaryPrimitives.ReadUInt16LittleEndian(rgce[(offset + 2)..]) + 1)),
                    _ => 0,
                };

            case 0x1C or 0x1D: // PtgErr, PtgBool
                return 2;
            case 0x1E: // PtgInt
                return 3;
            case 0x1F: // PtgNum
                return 9;
        }

        if (ptg is < 0x20 or >= 0x80)
        {
            return 0;
        }

        // Classed operands: the low five bits name the token, bits 5 and 6 its class.
        return (ptg & 0x1F) switch
        {
            0x00 => 15, // PtgArray: unused 4 + 2 + 4 + 4; its values are in rgcb.
            0x01 => 3,  // PtgFunc
            0x02 => 4,  // PtgFuncVar
            0x03 => 5,  // PtgName
            0x04 => 7,  // PtgRef: RgceLoc (6)
            0x05 => 13, // PtgArea: RgceArea (12)
            0x06 => 7,  // PtgMemArea: unused 4, cce 2; the subexpression follows as tokens.
            0x07 => 7,  // PtgMemErr
            0x08 => 7,  // PtgMemNoMem
            0x09 => 3,  // PtgMemFunc: cce 2
            0x0A => 7,  // PtgRefErr
            0x0B => 13, // PtgAreaErr
            0x0C => 7,  // PtgRefN
            0x0D => 13, // PtgAreaN
            0x19 => 7,  // PtgNameX: ixti 2, nameindex 4
            0x1A => 9,  // PtgRef3d: ixti 2, RgceLoc 6
            0x1B => 15, // PtgArea3d: ixti 2, RgceArea 12
            0x1C => 9,  // PtgRefErr3d
            0x1D => 15, // PtgAreaErr3d
            _ => 0,
        };
    }
}
