namespace XlClean.Core.Extract;

using System.Buffers.Binary;
using System.IO.Packaging;

/// <summary>How a limited .xlsb sheet treats one record, or one group of records, outside its cells.</summary>
internal enum XlsbRangeContent
{
    /// <summary>Kept unchanged; it holds no cell position, or the design leaves it alone.</summary>
    PositionFree,

    /// <summary>BrtWsDim, which becomes the extent of the cells that remain.</summary>
    Dimension,

    /// <summary>A merged cell, hyperlink, or validation: kept inside the range, dropped wholly outside it.</summary>
    Item,

    /// <summary>A conditional format with its rules, kept inside the range and dropped wholly outside it.</summary>
    WholeByPosition,

    /// <summary>An auto filter, sort state, or sparkline groups, which must lie fully inside the range.</summary>
    RequiredInside,

    /// <summary>A record group whose children are judged one by one; it goes when a filter empties it.</summary>
    Container,
}

/// <summary>A record, or a group of records from its begin to its end record, of a limited sheet.</summary>
/// <param name="Kind">How the range treats it.</param>
/// <param name="Records">
/// Every record of the unit in order; for a container only its begin and end record. An item's
/// records start with the BrtUid Excel writes before it, in a BrtACBegin group or bare, when it has one,
/// and a validation's with the BrtACBegin group of its list, when it has one.
/// </param>
/// <param name="Children">A container's units between its begin and end record; empty otherwise.</param>
internal sealed record XlsbUnit(XlsbRangeContent Kind, IReadOnlyList<Biff12Record> Records, IReadOnlyList<XlsbUnit> Children)
{
    /// <summary>Gets the record that says what the unit is: an item's first record after its uid and list, else the first.</summary>
    public Biff12Record Key => Kind == XlsbRangeContent.Item
        ? Records.First(record =>
            record.Type is not (XlsbExtractRecords.Uid or XlsbExtractRecords.AlternateContentBegin or XlsbExtractRecords.AlternateContentEnd or
                XlsbExtractRecords.DataValidationList))
        : Records[0];

    /// <summary>Gets the unit's records in stream order, a container's children included.</summary>
    public IEnumerable<Biff12Record> Flatten() =>
        Kind == XlsbRangeContent.Container
            ? Records.Take(1).Concat(Children.SelectMany(child => child.Flatten())).Concat(Records.Skip(1))
            : Records;
}

/// <summary>
/// Reads where the records of a limited .xlsb sheet sit on the grid and applies the sheet's kept
/// range to them (plans/extract-range.md); the .xlsb counterpart of <see cref="OpenXmlKeptRange"/>.
/// </summary>
/// <remarks>
/// <para>
/// Cells: a cell record belongs to the row of the BrtRowHdr before it. BrtCellMeta and
/// BrtValueMeta belong to the cell after them, a BrtShrFmla or BrtArrFmla to the formula cell
/// before it, and a BrtTable to the top-left cell of its result range. Excel writes a row's
/// BrtRwDescent in a BrtACBegin group directly before the row's BrtRowHdr, and it goes with that
/// row. Every other record among the cells of a limited sheet fails the file.
/// </para>
/// <para>
/// Elsewhere: merged cells, hyperlinks, conditional formats (BIFF12 and Excel 2010 forms), and
/// validations (both forms) are kept inside the range and dropped wholly outside it; a list record
/// group keeps its count right and goes when it is emptied, with the BrtFRTBegin or BrtACBegin
/// group around it. The BrtUid Excel writes before an item goes with the item. Auto filters, sort
/// states, and sparklines must be inside. Views, columns, page setup, protection, page breaks,
/// ignored errors, and links to drawings and tables are kept as they are. Fail closed: any other record type at the top level of a limited sheet fails the file,
/// and so do cell watches, scenarios, custom sheet views, controls, and OLE objects, which this
/// tool does not read on any sheet. Anything crossing the range's edge fails the file.
/// </para>
/// <para>
/// Layouts were confirmed against workbooks saved by desktop Excel 16 (Fixtures/README.md) except
/// where a comment says "spec only".
/// </para>
/// </remarks>
internal static class XlsbKeptRange
{
    private const string BinaryCommentsContentType = "application/vnd.ms-excel.comments";

    // BrtRowHdr: rw 4, ixfe 4, miyRw 2, flags 3, then ccolspan.
    private const int SpansOffset = 13;

    // Records that hold no cell position, or whose position the design leaves alone: sheet begin
    // and end, properties, views, panes and selections, column definitions, formatting info, the
    // uid of a BrtACBegin group, protection and protected ranges, phonetic info, margins, print
    // options, page setup, header and footer, page breaks, drawing, legacy drawing, and table part
    // links (CheckParts places their parts), background picture, color, sheet calc properties, and
    // ignored errors.
    private static readonly HashSet<int> PositionFree =
    [
        129, 130, 147, 133, 134, 137, 138, 151, 152, 60, 390, 391, 485, 1045, XlsbExtractRecords.Uid,
        535, 536, 678, 680, 537, 476, 477, 478, 479, 480, 392, 393, 394, 395, 396,
        550, 551, 552, 562, 564, 660, 661, 662, 663, 648, 649, 650, 1105, 1169, 1170,
    ];

    // Begin record to end record of the groups whose children are units of their own.
    private static readonly Dictionary<int, int> Containers = new()
    {
        [XlsbExtractRecords.FrtBegin] = XlsbExtractRecords.FrtEnd,
        [XlsbExtractRecords.AlternateContentBegin] = XlsbExtractRecords.AlternateContentEnd,
        [XlsbExtractRecords.BeginMergeCells] = XlsbExtractRecords.EndMergeCells,
        [XlsbExtractRecords.BeginDataValidations] = XlsbExtractRecords.EndDataValidations,
        [XlsbExtractRecords.BeginDataValidations14] = XlsbExtractRecords.EndDataValidations14,
        [XlsbExtractRecords.BeginConditionalFormattings] = XlsbExtractRecords.EndConditionalFormattings,
    };

    // Begin record to end record and kind of the groups judged whole.
    private static readonly Dictionary<int, (int End, XlsbRangeContent Kind)> Groups = new()
    {
        [XlsbExtractRecords.BeginConditionalFormatting] = (XlsbExtractRecords.EndConditionalFormatting, XlsbRangeContent.WholeByPosition),
        [XlsbExtractRecords.BeginConditionalFormatting14] = (XlsbExtractRecords.EndConditionalFormatting14, XlsbRangeContent.WholeByPosition),
        [XlsbExtractRecords.BeginAutoFilter] = (XlsbExtractRecords.EndAutoFilter, XlsbRangeContent.RequiredInside),
        [XlsbExtractRecords.BeginSortState] = (XlsbExtractRecords.EndSortState, XlsbRangeContent.RequiredInside),
        [XlsbExtractRecords.BeginSparklineGroups] = (XlsbExtractRecords.EndSparklineGroups, XlsbRangeContent.RequiredInside),
    };

    // The record types each group judged whole may hold, besides FRT and BrtACBegin groups and
    // uids. A group is placed by its own records alone, so any other record inside it, such as a
    // hyperlink the grammar puts outside an auto filter, would escape its own placement; it fails
    // the file. Auto filter: BrtBeginAFilter to BrtAFilterDateGroupItem (161-175),
    // BrtBeginCustomFilters14 and BrtCustomFilter14, and the sort state Excel writes in it. Sort
    // state: BrtBeginSortState, BrtEndSortState, BrtBeginSortCond, BrtEndSortCond, and their 2010
    // forms. Conditional format: its rules, color scales, data bars, icon sets, thresholds,
    // colors, and BrtCFRuleExt. Excel 2010 conditional format: the same records in their 2010
    // forms, BrtCFIcon, and the rule's own format (BrtBeginDXFs, BrtDXF, BrtEndDXFs: 505-507). Sparkline groups: the groups, their sparklines, and their colors.
    private static readonly Dictionary<int, HashSet<int>> GroupMembers = new()
    {
        [XlsbExtractRecords.BeginAutoFilter] =
            [161, 162, 163, 164, 165, 166, 167, 168, 169, 170, 171, 172, 173, 174, 175, 1178, 1180, 530, 531, 532, 533, 1152, 1153],
        [XlsbExtractRecords.BeginSortState] = [530, 531, 532, 533, 1152, 1153],
        [XlsbExtractRecords.BeginConditionalFormatting] = [461, 462, 463, 464, 465, 466, 467, 468, 469, 470, 471, 564, 1146],
        [XlsbExtractRecords.BeginConditionalFormatting14] = [1046, 1047, 1048, 1049, 1050, 1051, 1052, 1055, 1112, 1155, 1156, 1157, 1158, 505, 506, 507],
        [XlsbExtractRecords.BeginSparklineGroups] = [1058, 1059, 1041, 1042, 1043, 1056, 1057, 1055],
    };

    /// <summary>
    /// Places every record of a limited sheet's stream: cell-table records are outside when their
    /// cell or row is, by the rules in the remarks; every other record is reported as inside, for
    /// <see cref="Parse"/> and <see cref="Apply"/> to judge.
    /// </summary>
    /// <exception cref="ExtractFailureException">The cell table holds a record this class cannot place.</exception>
    /// <exception cref="InvalidDataException">A record that belongs to a cell or row has none.</exception>
    public static IEnumerable<(Biff12Record Record, bool Outside)> PlaceCells(IEnumerable<Biff12Record> records, CellArea range, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(range);
        bool inCells = false;
        bool rowOutside = false;
        bool? previousCellOutside = null;
        List<Biff12Record> pendingMeta = [];
        List<Biff12Record> pendingRowPrefix = [];
        using IEnumerator<Biff12Record> reader = records.GetEnumerator();
        while (reader.MoveNext())
        {
            Biff12Record record = reader.Current;
            if (!inCells)
            {
                inCells = record.Type == XlsbExtractRecords.BeginSheetData;
                yield return (record, false);
                continue;
            }

            bool? cellBefore = previousCellOutside;
            previousCellOutside = null;
            switch (record.Type)
            {
                case XlsbExtractRecords.EndSheetData:
                    if (pendingMeta.Count > 0)
                    {
                        throw new InvalidDataException($"Sheet '{sheetName}' has cell metadata that no cell follows.");
                    }

                    // No row follows, so the group places nothing.
                    foreach (Biff12Record held in pendingRowPrefix)
                    {
                        yield return (held, false);
                    }

                    pendingRowPrefix.Clear();
                    inCells = false;
                    yield return (record, false);
                    break;

                case XlsbExtractRecords.RowHeader:
                    if (pendingMeta.Count > 0)
                    {
                        throw new InvalidDataException($"Sheet '{sheetName}' has cell metadata that no cell follows.");
                    }

                    uint row = record.ReadUInt32(0);
                    rowOutside = row >= CellArea.MaximumRow || row + 1 < range.FirstRow || row + 1 > range.LastRow;
                    foreach (Biff12Record held in pendingRowPrefix)
                    {
                        yield return (held, rowOutside);
                    }

                    pendingRowPrefix.Clear();
                    yield return (record, rowOutside);
                    break;

                case XlsbExtractRecords.AlternateContentBegin:
                    pendingRowPrefix.Add(record);
                    while (true)
                    {
                        if (!reader.MoveNext())
                        {
                            throw new InvalidDataException($"Sheet '{sheetName}' has a record group that is not closed.");
                        }

                        pendingRowPrefix.Add(reader.Current);
                        if (reader.Current.Type == XlsbExtractRecords.AlternateContentEnd)
                        {
                            break;
                        }

                        if (reader.Current.Type != XlsbExtractRecords.RowDescent)
                        {
                            throw UnplacedRecord(sheetName, reader.Current.Type);
                        }
                    }

                    break;

                case XlsbExtractRecords.CellMeta or XlsbExtractRecords.ValueMeta:
                    pendingMeta.Add(record);
                    break;

                case XlsbExtractRecords.SharedFormula or XlsbExtractRecords.ArrayFormula:
                    yield return (record, cellBefore ??
                        throw new InvalidDataException($"Sheet '{sheetName}' has a shared or array formula that does not follow a cell."));
                    break;

                case XlsbExtractRecords.DataTable:
                    CellArea results = XlsbExtractRecords.Rectangle(record, 0);
                    yield return (record, !range.Contains(results.FirstRow, results.FirstColumn));
                    break;

                case int type when XlsbExtractRecords.IsCell(type):
                    uint column = record.ReadUInt32(0);
                    bool outside = rowOutside || column + 1 < range.FirstColumn || column + 1 > range.LastColumn;
                    foreach (Biff12Record held in pendingMeta)
                    {
                        yield return (held, outside);
                    }

                    pendingMeta.Clear();
                    previousCellOutside = outside;
                    yield return (record, outside);
                    break;

                default:
                    throw UnplacedRecord(sheetName, record.Type);
            }
        }
    }

    /// <summary>
    /// A row header with its column spans (rgBrtColspan) replaced. BrtRowHdr (2.4.726): rw 4,
    /// ixfe 4, miyRw 2, flags 3, ccolspan 4, then ccolspan pairs of colMic and colLast (4 each),
    /// zero-based.
    /// </summary>
    /// <returns>The same record when the spans do not change.</returns>
    public static Biff12Record WithSpans(Biff12Record rowHeader, IReadOnlyList<(uint First, uint Last)> spans)
    {
        ArgumentNullException.ThrowIfNull(spans);
        if (Spans(rowHeader).SequenceEqual(spans))
        {
            return rowHeader;
        }

        byte[] data = new byte[SpansOffset + 4 + (8 * spans.Count)];
        rowHeader.Data.AsSpan(0, SpansOffset).CopyTo(data);
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(SpansOffset), (uint)spans.Count);
        for (int index = 0; index < spans.Count; index++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(SpansOffset + 4 + (8 * index)), spans[index].First);
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(SpansOffset + 8 + (8 * index)), spans[index].Last);
        }

        return new Biff12Record(rowHeader.Type, data);
    }

    /// <summary>
    /// The column spans a row with cells in these zero-based columns must have: BrtColSpan
    /// (2.5.9) gives, for each block of 1024 columns that holds a cell, the columns of its first
    /// and last cell, and no span for a block without one.
    /// </summary>
    public static List<(uint First, uint Last)> SpansOf(IEnumerable<uint> columns) =>
        [.. columns
            .GroupBy(column => column / 1024)
            .OrderBy(block => block.Key)
            .Select(block => (block.Min(), block.Max()))];

    /// <summary>The column-span hints of a row header, zero-based.</summary>
    /// <exception cref="InvalidDataException">The record does not match its count.</exception>
    public static List<(uint First, uint Last)> Spans(Biff12Record rowHeader)
    {
        uint count = rowHeader.ReadUInt32(SpansOffset);
        if (SpansOffset + 4L + (8L * count) != rowHeader.Data.Length)
        {
            throw new InvalidDataException("A row header does not match its count of column spans.");
        }

        List<(uint First, uint Last)> spans = new((int)count);
        for (int index = 0; index < count; index++)
        {
            spans.Add((rowHeader.ReadUInt32(SpansOffset + 4 + (8 * index)), rowHeader.ReadUInt32(SpansOffset + 8 + (8 * index))));
        }

        return spans;
    }

    /// <summary>BrtWsDim (2.4.840) for cells spanning <paramref name="extent"/>; A1 for no cells, as Excel writes.</summary>
    public static Biff12Record Dimension(Biff12Record dimension, CellArea? extent)
    {
        dimension.RequireLength(16);
        byte[] data = (byte[])dimension.Data.Clone();
        BinaryPrimitives.WriteUInt32LittleEndian(data, (uint)(extent?.FirstRow - 1 ?? 0));
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), (uint)(extent?.LastRow - 1 ?? 0));
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), (uint)(extent?.FirstColumn - 1 ?? 0));
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(12), (uint)(extent?.LastColumn - 1 ?? 0));
        return data.AsSpan().SequenceEqual(dimension.Data) ? dimension : new Biff12Record(dimension.Type, data);
    }

    /// <summary>
    /// Gets a value indicating whether a data table lies inside the range, by the rule of
    /// <see cref="OpenXmlKeptRange.DataTableInside(CellArea, IEnumerable{CellArea}, CellArea)"/>.
    /// BrtTable (2.4.810): rfx (16), the result cells; rwInput1, colInput1 (4 each), the row input,
    /// or the only input of a one-input table; rwInput2, colInput2, the column input of a
    /// two-input table; flags, where bit 1 (fTable2) marks a two-input table (Excel 16 writes 0x10
    /// for a column-input table, 0x11 for a row-input table, and 0x03 for a two-input table, whose
    /// .xlsx forms carry <c>dt2D</c> and <c>dtr</c> to match). The second input "MUST be ignored"
    /// when fTable2 is 0, so only a two-input table counts it.
    /// </summary>
    public static bool DataTableInside(Biff12Record table, CellArea range)
    {
        ArgumentNullException.ThrowIfNull(range);
        table.RequireLength(33);
        List<(uint Row, uint Column)> inputs = [(table.ReadUInt32(16), table.ReadUInt32(20))];
        if ((table.Data[32] & 0x02) != 0)
        {
            inputs.Add((table.ReadUInt32(24), table.ReadUInt32(28)));
        }

        // An input past the sheet is never inside.
        return inputs.All(input => input.Row < CellArea.MaximumRow && input.Column < CellArea.MaximumColumn) &&
            OpenXmlKeptRange.DataTableInside(
                XlsbExtractRecords.Rectangle(table, 0),
                inputs.Select(input => CellArea.Cell((int)input.Row + 1, (int)input.Column + 1)),
                range);
    }

    /// <summary>
    /// Groups the records before or after a limited sheet's cell table into units, by the rules
    /// in the remarks.
    /// </summary>
    /// <exception cref="ExtractFailureException">A record is not classified.</exception>
    /// <exception cref="InvalidDataException">A group is not closed.</exception>
    public static List<XlsbUnit> Parse(IReadOnlyList<Biff12Record> records, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(records);
        int index = 0;
        List<XlsbUnit> units = Parse(records, ref index, null, sheetName);
        return index == records.Count
            ? units
            : throw new InvalidDataException($"Sheet '{sheetName}' closes a record group it did not open.");
    }

    /// <summary>
    /// Applies the kept range to the units of a limited sheet: keeps what is inside, drops what is
    /// wholly outside, and rewrites the dimension and list counts.
    /// </summary>
    /// <param name="units">The units, as <see cref="Parse"/> read them.</param>
    /// <param name="range">The sheet's kept range.</param>
    /// <param name="sheetName">The sheet, for failure messages.</param>
    /// <param name="keptExtent">The extent of the cells that remain; null when none does.</param>
    /// <param name="hyperlinks">Collects the relationships of kept and dropped hyperlinks.</param>
    /// <exception cref="ExtractFailureException">Content crosses the range's edge or lies outside it where it must be inside.</exception>
    public static List<XlsbUnit> Apply(
        IReadOnlyList<XlsbUnit> units,
        CellArea range,
        string sheetName,
        CellArea? keptExtent,
        OpenXmlKeptRange.HyperlinkRelationships hyperlinks)
    {
        ArgumentNullException.ThrowIfNull(units);
        ArgumentNullException.ThrowIfNull(hyperlinks);
        List<XlsbUnit> kept = [];
        foreach (XlsbUnit unit in units)
        {
            switch (unit.Kind)
            {
                case XlsbRangeContent.PositionFree:
                    kept.Add(unit);
                    break;

                case XlsbRangeContent.Dimension:
                    kept.Add(unit with { Records = [Dimension(unit.Records[0], keptExtent)] });
                    break;

                case XlsbRangeContent.Item or XlsbRangeContent.WholeByPosition:
                    bool inside = OpenXmlKeptRange.Judge(Describe(unit.Key.Type), Areas(unit), range, sheetName);
                    if (unit.Key.Type == XlsbExtractRecords.HLink &&
                        XlsbExtractRecords.Hyperlink(unit.Key).RelationshipId is { Length: > 0 } id)
                    {
                        (inside ? hyperlinks.Kept : hyperlinks.Dropped).Add(id);
                    }

                    if (inside)
                    {
                        kept.Add(unit);
                    }

                    break;

                case XlsbRangeContent.RequiredInside:
                    foreach ((string what, CellArea area) in RequiredAreas(unit))
                    {
                        OpenXmlKeptRange.RequireInside(what, area, range, sheetName);
                    }

                    kept.Add(unit);
                    break;

                case XlsbRangeContent.Container:
                    List<XlsbUnit> children = Apply(unit.Children, range, sheetName, keptExtent, hyperlinks);
                    if (children.Count == 0 && unit.Children.Count > 0)
                    {
                        break;
                    }

                    kept.Add(unit with { Records = [WithCount(unit.Records[0], children), unit.Records[1]], Children = children });
                    break;
            }
        }

        return kept;
    }

    /// <summary>The cells an item or a conditional format applies to.</summary>
    public static IReadOnlyList<CellArea> Areas(XlsbUnit unit)
    {
        ArgumentNullException.ThrowIfNull(unit);
        Biff12Record first = unit.Key;
        return first.Type switch
        {
            XlsbExtractRecords.MergeCell or XlsbExtractRecords.HLink => [XlsbExtractRecords.Rectangle(first, 0)],
            XlsbExtractRecords.DataValidation => XlsbExtractRecords.Rectangles(first, 4),

            // BrtBeginConditionalFormatting (2.4.20): ccf 4, fPivot 4, sqrfx.
            XlsbExtractRecords.BeginConditionalFormatting => XlsbExtractRecords.Rectangles(first, 8),
            XlsbExtractRecords.DataValidation14 or XlsbExtractRecords.BeginConditionalFormatting14 => FutureRecordAreas(first),
            _ => throw new InvalidOperationException($"Record {first.Type} has no cell list."),
        };
    }

    /// <summary>
    /// The areas content that must lie inside the range covers: an auto filter's range and the
    /// ranges of its sort state and sort conditions, a sort state's, and each sparkline's cell.
    /// </summary>
    public static IEnumerable<(string What, CellArea Area)> RequiredAreas(XlsbUnit unit)
    {
        ArgumentNullException.ThrowIfNull(unit);
        foreach (Biff12Record record in unit.Records)
        {
            switch (record.Type)
            {
                case XlsbExtractRecords.BeginAutoFilter:
                    // BrtBeginAFilter (2.4.12): rfx.
                    yield return ("auto filter", XlsbExtractRecords.Rectangle(record, 0));
                    break;

                case XlsbExtractRecords.BeginSortState or XlsbExtractRecords.BeginSortCondition:
                    // BrtBeginSortState (2.4.239) and BrtBeginSortCond (2.4.237): flags 2, rfx.
                    yield return ("sort state", XlsbExtractRecords.Rectangle(record, 2));
                    break;

                case XlsbExtractRecords.Sparkline:
                    foreach (CellArea area in FutureRecordAreas(record))
                    {
                        yield return ("sparkline", area);
                    }

                    break;
            }
        }
    }

    /// <summary>
    /// The cells a location record's formulas apply to, for their shift: a conditional format's
    /// rules and thresholds take their group's list, a validation its own; null for any other.
    /// </summary>
    /// <param name="record">The location record.</param>
    /// <param name="conditionalFormat">The list of the conditional format the record is in, if any.</param>
    public static IReadOnlyList<CellArea>? LocationAreas(Biff12Record record, IReadOnlyList<CellArea>? conditionalFormat)
    {
        return record.Type switch
        {
            XlsbExtractRecords.DataValidation => XlsbExtractRecords.Rectangles(record, 4),
            XlsbExtractRecords.DataValidation14 => FutureRecordAreas(record),
            XlsbExtractRecords.Sparkline or 1041 or XlsbExtractRecords.BeginDataValidations14 => null,
            _ => conditionalFormat,
        };
    }

    /// <summary>The list of a record that opens a conditional format; null for any other record.</summary>
    public static IReadOnlyList<CellArea>? ConditionalFormatAreas(Biff12Record record)
    {
        return record.Type switch
        {
            XlsbExtractRecords.BeginConditionalFormatting => XlsbExtractRecords.Rectangles(record, 8),
            XlsbExtractRecords.BeginConditionalFormatting14 => FutureRecordAreas(record),
            _ => null,
        };
    }

    /// <summary>
    /// Fails the file unless every part a limited sheet relates to keeps its positions inside the
    /// range: tables, pivot tables, and comments, which are binary in .xlsb, and drawings, legacy
    /// drawings, and threaded comments, which are XML in both formats. Any other relationship type
    /// but the binary index fails the file too.
    /// </summary>
    /// <exception cref="ExtractFailureException">A position is outside the range or cannot be read.</exception>
    public static void CheckParts(PackagePart sheetPart, CellArea range, string sheetName, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(sheetPart);
        ArgumentNullException.ThrowIfNull(range);
        foreach (PackageRelationship relationship in sheetPart.GetRelationships())
        {
            if (OpenXmlKeptRange.IsPositionFreeRelationship(relationship.RelationshipType) ||
                relationship.RelationshipType == XlsbSheetExtractor.BinaryIndexRelationship)
            {
                continue;
            }

            PackagePart part = OpenXmlKeptRange.RelatedPart(sheetPart, relationship, sheetName);
            switch (relationship.RelationshipType)
            {
                case XlsbPackage.TableRelationship:
                    // BrtBeginList (2.4.100): rfxList first.
                    Biff12Record list = Single(part, XlsbExtractRecords.BeginList, cancellationToken);
                    OpenXmlKeptRange.RequireInside("table", XlsbExtractRecords.Rectangle(list, 0), range, sheetName);
                    break;

                case XlsbExtractWorkbook.PivotTableRelationship:
                    OpenXmlKeptRange.RequireInside("pivot table", PivotTableArea(part, cancellationToken), range, sheetName);
                    break;

                case OpenXmlExtractWorkbook.RelationshipNamespace + "/comments"
                    when string.Equals(part.ContentType, BinaryCommentsContentType, StringComparison.OrdinalIgnoreCase):
                    // BrtBeginComment (2.4.24): iauthor (4), rfx, guid (16).
                    foreach (Biff12Record comment in XlsbPackage.ReadAllRecords(part, cancellationToken)
                        .Where(record => record.Type == XlsbExtractRecords.BeginComment))
                    {
                        OpenXmlKeptRange.RequireInside("comment", XlsbExtractRecords.Rectangle(comment, 4), range, sheetName);
                    }

                    break;

                default:
                    if (!OpenXmlKeptRange.CheckDrawingPart(relationship.RelationshipType, part, range, sheetName))
                    {
                        throw OpenXmlKeptRange.UnplacedPart(sheetName, part.Uri, relationship.RelationshipType);
                    }

                    break;
            }
        }
    }

    /// <summary>What a unit's first record is, for a failure message.</summary>
    public static string Describe(int type) =>
        type switch
        {
            XlsbExtractRecords.MergeCell => "merged cell",
            XlsbExtractRecords.HLink => "hyperlink",
            XlsbExtractRecords.DataValidation or XlsbExtractRecords.DataValidation14 => "data validation",
            _ => "conditional format",
        };

    private static List<XlsbUnit> Parse(IReadOnlyList<Biff12Record> records, ref int index, int? end, string sheetName)
    {
        List<XlsbUnit> units = [];
        while (index < records.Count && records[index].Type != end)
        {
            Biff12Record record = records[index];
            if (Containers.TryGetValue(record.Type, out int containerEnd) && ItemLength(records, index) is null)
            {
                index++;
                List<XlsbUnit> children = Parse(records, ref index, containerEnd, sheetName);
                if (index >= records.Count)
                {
                    throw new InvalidDataException($"Sheet '{sheetName}' has a record group {record.Type} that is not closed.");
                }

                units.Add(new XlsbUnit(XlsbRangeContent.Container, [record, records[index++]], children));
                continue;
            }

            if (Groups.TryGetValue(record.Type, out (int End, XlsbRangeContent Kind) group))
            {
                // Everything up to the end record that matches this begin, counting nested ones.
                int depth = 0;
                int first = index;
                do
                {
                    if (index >= records.Count)
                    {
                        throw new InvalidDataException($"Sheet '{sheetName}' has a record group {record.Type} that is not closed.");
                    }

                    depth += records[index].Type == record.Type ? 1 : records[index].Type == group.End ? -1 : 0;
                    index++;
                }
                while (depth > 0);

                List<Biff12Record> members = [.. records.Skip(first).Take(index - first)];
                foreach (Biff12Record member in members)
                {
                    if (!GroupMembers[record.Type].Contains(member.Type) &&
                        member.Type is not (XlsbExtractRecords.FrtBegin or XlsbExtractRecords.FrtEnd or
                            XlsbExtractRecords.AlternateContentBegin or XlsbExtractRecords.AlternateContentEnd or XlsbExtractRecords.Uid))
                    {
                        throw UnplacedRecord(sheetName, member.Type);
                    }
                }

                units.Add(new XlsbUnit(group.Kind, members, []));
                continue;
            }

            if (ItemLength(records, index) is int itemLength)
            {
                units.Add(new XlsbUnit(XlsbRangeContent.Item, [.. records.Skip(index).Take(itemLength)], []));
                index += itemLength;
                continue;
            }

            switch (record.Type)
            {
                case XlsbExtractRecords.SheetDimension:
                    units.Add(new XlsbUnit(XlsbRangeContent.Dimension, [record], []));
                    break;

                case int type when PositionFree.Contains(type):
                    units.Add(new XlsbUnit(XlsbRangeContent.PositionFree, [record], []));
                    break;

                default:
                    throw UnplacedRecord(sheetName, record.Type);
            }

            index++;
        }

        return units;
    }

    // The records of the item at index: a merged cell, hyperlink, or validation, after the uid
    // Excel writes before it in a BrtACBegin group (or bare, spec only). A validation may also
    // follow its list in a BrtACBegin group (DVALS and DVALS14: [ACUID] [ACDVALLIST] BrtDVal,
    // ACDVALLIST being BrtACBegin, BrtDValList, BrtACEnd; spec only), whose BrtDValList (2.4.358)
    // replaces the formula of the validation after it, so the two go together. Null when no item
    // starts there.
    private static int? ItemLength(IReadOnlyList<Biff12Record> records, int index)
    {
        int prefix = Group(index, XlsbExtractRecords.Uid) ? 3 : At(index) == XlsbExtractRecords.Uid ? 1 : 0;
        if (Group(index + prefix, XlsbExtractRecords.DataValidationList))
        {
            return At(index + prefix + 3) is XlsbExtractRecords.DataValidation or XlsbExtractRecords.DataValidation14 ? prefix + 4 : null;
        }

        return At(index + prefix) switch
        {
            XlsbExtractRecords.MergeCell or XlsbExtractRecords.HLink or
                XlsbExtractRecords.DataValidation or XlsbExtractRecords.DataValidation14 => prefix + 1,
            _ => null,
        };

        int? At(int position) => position < records.Count ? records[position].Type : null;

        bool Group(int position, int type) =>
            At(position) == XlsbExtractRecords.AlternateContentBegin &&
            At(position + 1) == type &&
            At(position + 2) == XlsbExtractRecords.AlternateContentEnd;
    }

    // A filtered list's begin record with its count of the items left. BrtBeginMergeCells
    // (2.4.98): cmcs first. BrtBeginDVals (2.4.33): flags 2, xLeft 4, yTop 4, unused 4, idvMac.
    // BrtBeginDVals14 (2.4.34): an FRTHeader, then the BrtBeginDVals fields; Excel writes the
    // header without payload.
    private static Biff12Record WithCount(Biff12Record begin, List<XlsbUnit> children)
    {
        int offset = begin.Type switch
        {
            XlsbExtractRecords.BeginMergeCells => 0,
            XlsbExtractRecords.BeginDataValidations => 14,
            XlsbExtractRecords.BeginDataValidations14 when begin.ReadUInt32(0) == 0 => 18,
            XlsbExtractRecords.BeginDataValidations14 => throw ExtractFailureException.Unsupported(
                "A validation list's future-record header declares content this tool does not read, so the list cannot be limited to a range."),
            _ => -1,
        };
        if (offset < 0)
        {
            return begin;
        }

        begin.RequireLength(offset + 4);
        uint count = (uint)children.Count(child => child.Kind == XlsbRangeContent.Item);
        if (begin.ReadUInt32(offset) == count)
        {
            return begin;
        }

        byte[] data = (byte[])begin.Data.Clone();
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(offset), count);
        return new Biff12Record(begin.Type, data);
    }

    private static IReadOnlyList<CellArea> FutureRecordAreas(Biff12Record record)
    {
        IReadOnlyList<CellArea> areas = XlsbExtractRecords.FutureRecordRectangles(record);
        return areas.Count > 0 ? areas : throw new InvalidDataException($"Binary workbook record {record.Type} has no cell list.");
    }

    // The pivot table report, body and page area ([MS-XLSB] 2.2.5.3.8.1). BrtBeginSXLocation
    // (2.4.267): rfxGeom (16), the body; rwFirstHead, rwFirstData, colFirstData, crwPage, ccolPage
    // (4 each), the page area's rows and columns. The page area runs from row rwFirst - crwPage - 1
    // to rwFirst - 2 and from column colFirst to colFirst + ccolPage - 1. Without page fields it is
    // row rwFirst - 2 across the body when fNewDropZones in BrtBeginSXView (2.4.278: bit 4 of byte
    // 8) is clear, the classic layout, and nothing when it is set. Page columns without page rows
    // are read as one row, and a count past the sheet reaches its edge; both only fail more. The
    // page-field counts and the classic layout are spec only (the fixture has neither).
    private static CellArea PivotTableArea(PackagePart part, CancellationToken cancellationToken)
    {
        Biff12Record[] records = [.. XlsbPackage.ReadRecords(part, cancellationToken)
            .Where(record => record.Type is XlsbExtractRecords.BeginPivotLocation or XlsbExtractRecords.BeginSXView)];
        Biff12Record location = Single(records, part, XlsbExtractRecords.BeginPivotLocation);
        Biff12Record view = Single(records, part, XlsbExtractRecords.BeginSXView);
        location.RequireLength(36);
        view.RequireLength(9);
        CellArea body = XlsbExtractRecords.Rectangle(location, 0);
        long pageRows = location.ReadUInt32(28);
        long pageColumns = location.ReadUInt32(32);
        if (pageRows == 0 && pageColumns == 0 && (view.Data[8] & 0x10) != 0)
        {
            return body;
        }

        return new CellArea(
            (int)Math.Max(1, body.FirstRow - Math.Max(pageRows, 1) - 1),
            body.FirstColumn,
            body.LastRow,
            (int)Math.Min(CellArea.MaximumColumn, Math.Max(body.LastColumn, body.FirstColumn + pageColumns - 1)));
    }

    private static Biff12Record Single(PackagePart part, int type, CancellationToken cancellationToken) =>
        Single(XlsbPackage.ReadRecords(part, cancellationToken).Where(record => record.Type == type), part, type);

    private static Biff12Record Single(IEnumerable<Biff12Record> records, PackagePart part, int type) =>
        records.Where(record => record.Type == type).ToArray() is [Biff12Record record]
            ? record
            : throw new InvalidDataException($"Part '{part.Uri}' does not have exactly one binary record {type}.");

    private static ExtractFailureException UnplacedRecord(string sheetName, int type) =>
        ExtractFailureException.Unsupported(
            $"Sheet '{sheetName}' has binary record type {type}, which this tool cannot place within its kept range.");
}

/// <summary>
/// Streams a limited sheet's records with its kept range applied: cell-table records outside the
/// range are dropped, a kept row that lost cells gets column spans rebuilt from the cells left,
/// and the records around the cell table go through <see cref="XlsbKeptRange.Apply"/>.
/// </summary>
/// <param name="range">The sheet's kept range.</param>
/// <param name="keptExtent">The extent of the cells that remain; null when none does.</param>
/// <param name="sheetName">The sheet, for failure messages.</param>
internal sealed class XlsbLimitedSheet(CellArea range, CellArea? keptExtent, string sheetName)
{
    /// <summary>Gets a value indicating whether a record was dropped or rewritten.</summary>
    public bool Changed { get; private set; }

    /// <summary>Gets the relationships of the hyperlinks kept and dropped.</summary>
    public OpenXmlKeptRange.HyperlinkRelationships Hyperlinks { get; } = new();

    /// <summary>The records to write, in order.</summary>
    public IEnumerable<Biff12Record> Filter(IEnumerable<Biff12Record> records)
    {
        List<Biff12Record> around = [];
        bool inCells = false;
        bool seenCells = false;

        // A kept row is held until its cells are read: a span must start and end at a cell, so a
        // row that lost a cell gets its spans rebuilt from the cells left. A row that lost none
        // keeps its header as it is.
        List<Biff12Record> row = [];
        List<uint> rowColumns = [];
        bool rowLostCell = false;
        foreach ((Biff12Record record, bool outside) in XlsbKeptRange.PlaceCells(records, range, sheetName))
        {
            if (!seenCells && record.Type == XlsbExtractRecords.BeginSheetData)
            {
                foreach (Biff12Record kept in Apply(around))
                {
                    yield return kept;
                }

                around.Clear();
                inCells = seenCells = true;
                yield return record;
                continue;
            }

            if (!inCells)
            {
                around.Add(record);
                continue;
            }

            inCells = record.Type != XlsbExtractRecords.EndSheetData;
            if (record.Type is XlsbExtractRecords.RowHeader or XlsbExtractRecords.EndSheetData)
            {
                foreach (Biff12Record kept in FinishRow())
                {
                    yield return kept;
                }
            }

            if (outside)
            {
                Changed = true;
                rowLostCell |= row.Count > 0 && XlsbExtractRecords.IsCell(record.Type);
                continue;
            }

            if (record.Type == XlsbExtractRecords.RowHeader || row.Count > 0)
            {
                row.Add(record);
                if (XlsbExtractRecords.IsCell(record.Type))
                {
                    rowColumns.Add(record.ReadUInt32(0));
                }

                continue;
            }

            yield return record;
        }

        foreach (Biff12Record kept in Apply(around))
        {
            yield return kept;
        }

        IEnumerable<Biff12Record> FinishRow()
        {
            if (row.Count == 0)
            {
                return [];
            }

            Biff12Record[] held = [.. row];
            if (rowLostCell)
            {
                held[0] = XlsbKeptRange.WithSpans(held[0], XlsbKeptRange.SpansOf(rowColumns));
                Changed |= !ReferenceEquals(held[0].Data, row[0].Data);
            }

            row.Clear();
            rowColumns.Clear();
            rowLostCell = false;
            return held;
        }
    }

    private List<Biff12Record> Apply(List<Biff12Record> records)
    {
        List<Biff12Record> kept = [.. XlsbKeptRange
            .Apply(XlsbKeptRange.Parse(records, sheetName), range, sheetName, keptExtent, Hyperlinks)
            .SelectMany(unit => unit.Flatten())];
        Changed |= kept.Count != records.Count || kept.Where((record, index) => !ReferenceEquals(record.Data, records[index].Data)).Any();
        return kept;
    }
}
