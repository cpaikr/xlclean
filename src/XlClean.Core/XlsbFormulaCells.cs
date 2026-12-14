namespace XlClean.Core;

using System.Buffers.Binary;
using XlClean.Core.Extract;

/// <summary>
/// The .xlsb rules every operation uses to replace a formula cell by its saved value and to ask
/// Excel to recalculate on load. Record numbers and layouts were confirmed against Excel output.
/// </summary>
/// <remarks>
/// A BIFF12 formula record always stores its last result, so a binary workbook cannot have a
/// missing cached value.
/// </remarks>
internal static class XlsbFormulaCells
{
    public const int CellBlank = 1;
    public const int CellRk = 2;
    public const int CellError = 3;
    public const int CellBoolean = 4;
    public const int CellReal = 5;
    public const int CellString = 6;
    public const int FormulaString = 8;
    public const int FormulaNumber = 9;
    public const int FormulaBoolean = 10;
    public const int FormulaError = 11;
    public const int CalculationProperties = 157;

    /// <summary>The Cell structure every cell record starts with: column (4), style and flags (4).</summary>
    public const int CellLength = 8;

    /// <summary>Whether a record holds one cell: BrtCellBlank to BrtFmlaError, or BrtCellRString.</summary>
    public static bool IsCell(int recordType) =>
        recordType is (>= CellBlank and <= FormulaError) or XlsbExtractRecords.CellRichString;

    /// <summary>
    /// The number of a BrtCellRk: an [MS-XLSB] RkNumber, which is a 30-bit integer or the high 30
    /// bits of a double, either one divided by 100 when its lowest bit is set.
    /// </summary>
    public static double ReadRkNumber(Biff12Record cell)
    {
        uint rk = cell.ReadUInt32(CellLength);
        double number = (rk & 0x2) != 0
            ? (int)rk >> 2
            : BitConverter.UInt64BitsToDouble((ulong)(rk & 0xFFFF_FFFC) << 32);
        return (rk & 0x1) != 0 ? number / 100 : number;
    }

    /// <summary>The number of a BrtCellReal.</summary>
    public static double ReadRealNumber(Biff12Record cell)
    {
        cell.RequireLength(CellLength + sizeof(double));
        return BinaryPrimitives.ReadDoubleLittleEndian(cell.Data.AsSpan(CellLength));
    }

    public static bool IsFormula(int recordType) => recordType is >= FormulaString and <= FormulaError;

    /// <summary>
    /// The value record that shows what a formula record ([MS-XLSB] 2.4.684 to 2.4.687) last
    /// calculated: the cell and its value, without the flags and the formula that follow them.
    /// </summary>
    public static Biff12Record ToValueRecord(Biff12Record formula)
    {
        byte[] data = formula.Data;
        switch (formula.Type)
        {
            case FormulaNumber:
                formula.RequireLength(CellLength + sizeof(double) + sizeof(ushort));
                return new Biff12Record(CellReal, data[..(CellLength + sizeof(double))]);

            case FormulaBoolean:
                formula.RequireLength(CellLength + 1 + sizeof(ushort));
                return new Biff12Record(CellBoolean, data[..(CellLength + 1)]);

            case FormulaError:
                formula.RequireLength(CellLength + 1 + sizeof(ushort));
                return new Biff12Record(CellError, data[..(CellLength + 1)]);

            case FormulaString:
                _ = formula.ReadWideString(CellLength, out int valueEnd);
                formula.RequireLength(valueEnd + sizeof(ushort));
                return new Biff12Record(CellString, data[..valueEnd]);

            default:
                throw new InvalidOperationException($"Record {formula.Type} is not a formula cell.");
        }
    }

    /// <summary>The offset of a formula record's CellParsedFormula, after its value and flags.</summary>
    public static int FormulaOffset(Biff12Record formula)
    {
        switch (formula.Type)
        {
            case FormulaNumber:
                return CellLength + sizeof(double) + sizeof(ushort);
            case FormulaBoolean or FormulaError:
                return CellLength + 1 + sizeof(ushort);
            case FormulaString:
                _ = formula.ReadWideString(CellLength, out int valueEnd);
                return valueEnd + sizeof(ushort);
            default:
                throw new InvalidOperationException($"Record {formula.Type} is not a formula cell.");
        }
    }

    /// <summary>Whether BrtCalcProp.fAutoRecalc says the workbook calculates manually.</summary>
    public static bool IsManualCalculation(Biff12Record calculationProperties)
    {
        calculationProperties.RequireLength(CalculationPropertiesLayout.FlagsOffset + sizeof(ushort));
        return calculationProperties.ReadUInt32(CalculationPropertiesLayout.AutoRecalcOffset) == 0;
    }

    /// <summary>BrtCalcProp with recalcID cleared and full calculation on load requested.</summary>
    public static Biff12Record RequestFullCalculation(Biff12Record calculationProperties)
    {
        calculationProperties.RequireLength(CalculationPropertiesLayout.FlagsOffset + sizeof(ushort));
        byte[] data = (byte[])calculationProperties.Data.Clone();
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(CalculationPropertiesLayout.RecalcIdOffset), 0);
        Span<byte> flags = data.AsSpan(CalculationPropertiesLayout.FlagsOffset, sizeof(ushort));
        BinaryPrimitives.WriteUInt16LittleEndian(
            flags,
            (ushort)(BinaryPrimitives.ReadUInt16LittleEndian(flags) | CalculationPropertiesLayout.ForceRecalculationFlags));
        return new Biff12Record(calculationProperties.Type, data);
    }

    /// <summary>BrtCalcProp: recalcID, fAutoRecalc, cCalcCount, xnumDelta, cUserThreadCount, flags.</summary>
    private static class CalculationPropertiesLayout
    {
        public const int RecalcIdOffset = 0;
        public const int AutoRecalcOffset = 4;
        public const int FlagsOffset = 24;

        /// <summary>
        /// fFullCalcOnLoad (bit 0), fSomeUncalced (bit 4), and fNoDeps (bit 8): the binary
        /// forms of .xlsx fullCalcOnLoad, calcCompleted="0", and forceFullCalc, confirmed by
        /// saving Excel workbooks with each setting.
        /// </summary>
        public const ushort ForceRecalculationFlags = 0x0001 | 0x0010 | 0x0100;
    }
}
