namespace XlClean.Core.Profiles;

using System.Globalization;
using System.IO.Packaging;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using XlClean.Core.Extract;
using XlClean.Core.Styles;

/// <summary>What a workbook says about its own cleaning.</summary>
/// <param name="Sheets">Every sheet of the workbook, in workbook order, the rule sheet included.</param>
/// <param name="Profiles">The profiles of the rule sheet, in the order of their first rows.</param>
internal sealed record WorkbookRules(IReadOnlyList<WorkbookSheet> Sheets, IReadOnlyList<CleaningProfile> Profiles);

/// <summary>Reads the rule sheet of a workbook of either format family.</summary>
/// <remarks>
/// Only literals are read. A formula, an error value, or a typed date in columns A to D fails the
/// file, because the rules must not depend on a saved result that may be stale. A number is read
/// as its shortest text, so a sheet named 2024 can be typed as a number. Anything that could hide a
/// rule, such as an invisible character in a name, fails the file too.
/// </remarks>
internal static partial class RuleSheetReader
{
    private static readonly XNamespace Main = OpenXmlExtractWorkbook.Main;

    /// <exception cref="RuleSheetException">The workbook has no rule sheet, or one this tool does not recognize.</exception>
    public static WorkbookRules Read(string workbookPath, WorkbookFormat format, CancellationToken cancellationToken)
    {
        if (format != WorkbookFormat.Binary)
        {
            return OpenXmlWorkbook.DescribingMalformedPackage(() => ReadOpenXml(workbookPath, cancellationToken));
        }

        try
        {
            return ReadBinary(workbookPath, cancellationToken);
        }
        catch (ArgumentException exception)
        {
            throw XlsbPackage.MalformedPackage(exception);
        }
    }

    private static WorkbookRules ReadOpenXml(string workbookPath, CancellationToken cancellationToken)
    {
        using Package package = Package.Open(workbookPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        OpenXmlExtractWorkbook workbook = OpenXmlExtractWorkbook.Read(package);
        WorkbookSheet[] sheets = [.. workbook.Sheets.Select(sheet => sheet.Info)];
        PackagePart ruleSheet = workbook.Sheets[FindRuleSheet(sheets)].Part!;

        RuleCells<int> cells = new();
        using (Stream stream = ruleSheet.GetStream(FileMode.Open, FileAccess.Read))
        using (XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings))
        {
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
                    reader.LocalName == "sheetData" && reader.NamespaceURI == Main.NamespaceName)
                {
                    using XmlReader sheetData = reader.ReadSubtree();
                    ReadSheetData(sheetData, cells, cancellationToken);
                }
            }
        }

        PackagePart? sharedStrings = OpenXmlStyleReader
            .GetRelatedParts(workbook.WorkbookPart, OpenXmlExtractWorkbook.SharedStringsRelationship)
            .SingleOrDefault();
        return new WorkbookRules(
            Array.AsReadOnly(sheets),
            RuleSheetParser.Parse(cells.ToRows(wanted => ReadSharedStrings(sharedStrings, wanted, cancellationToken))));
    }

    private static void ReadSheetData(XmlReader reader, RuleCells<int> cells, CancellationToken cancellationToken)
    {
        int row = 0;
        int column = 0;
        bool hasNode = reader.Read();
        while (hasNode)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element || reader.Depth == 0)
            {
                hasNode = reader.Read();
                continue;
            }

            // sheetData holds rows and a row holds cells. Anything else, such as alternate content,
            // could hold a rule that would be skipped or read twice.
            if (reader.NamespaceURI != Main.NamespaceName || reader.LocalName != (reader.Depth == 1 ? "row" : "c"))
            {
                throw Unreadable(reader.Name);
            }

            // A row or cell without a reference follows the one before it.
            if (reader.Depth == 1)
            {
                row = reader.GetAttribute("r") is { } number ? ParseRowNumber(number) : row + 1;
                column = 0;
                hasNode = reader.Read();
                continue;
            }

            (row, column) = reader.GetAttribute("r") is { } reference ? ParseReference(reference) : (row, column + 1);
            if (column > RuleSheetParser.ColumnCount)
            {
                reader.Skip();
            }
            else
            {
                AddCell((XElement)XNode.ReadFrom(reader), row, column, cells);
            }

            // Both leave the reader on the node after the cell.
            hasNode = !reader.EOF;
        }
    }

    private static void AddCell(XElement cell, int row, int column, RuleCells<int> cells)
    {
        if (cell.Elements().FirstOrDefault(child => child.Name.Namespace != Main) is { } unknown)
        {
            throw Unreadable(unknown.Name.LocalName);
        }

        if (cell.Element(Main + "f") is not null)
        {
            throw HoldsFormula(row, column);
        }

        string type = (string?)cell.Attribute("t") ?? "n";
        string? value = (string?)cell.Element(Main + "v");
        if (type == "inlineStr")
        {
            cells.Add(row, column, cell.Element(Main + "is") is { } inline ? RichText(inline) : null);
            return;
        }

        if (string.IsNullOrEmpty(value))
        {
            return;
        }

        switch (type)
        {
            case "s":
                cells.AddShared(row, column, int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index)
                    ? index
                    : throw MissingSharedString());
                break;
            case "str":
                cells.Add(row, column, Unescape(value));
                break;
            case "n":
                cells.Add(row, column, double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                    ? NumberText(number)
                    : throw new InvalidDataException($"The '{RuleSheet.Name}' sheet has a number written as '{value}'."));
                break;
            case "b":
                cells.Add(row, column, BooleanText(value is "1" or "true"));
                break;
            case "e":
                throw HoldsError(row, column);
            default:
                throw RuleSheetException.AtCell(row, column, $"has the cell type '{type}'; type the rule as text or a plain number.");
        }
    }

    private static Dictionary<int, string> ReadSharedStrings(PackagePart? part, IReadOnlySet<int> wanted, CancellationToken cancellationToken)
    {
        Dictionary<int, string> strings = [];
        if (part is null)
        {
            return strings;
        }

        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        int index = 0;
        bool hasNode = reader.Read();
        while (hasNode && strings.Count < wanted.Count)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "si" || reader.NamespaceURI != Main.NamespaceName)
            {
                hasNode = reader.Read();
                continue;
            }

            if (wanted.Contains(index))
            {
                strings.Add(index, RichText((XElement)XNode.ReadFrom(reader)));
            }
            else
            {
                reader.Skip();
            }

            index++;
            hasNode = !reader.EOF;
        }

        return strings;
    }

    // CT_Rst: plain text, or runs of formatted text. Phonetic text is not part of the value.
    private static string RichText(XElement richText)
    {
        StringBuilder text = new();
        foreach (XElement child in richText.Elements())
        {
            if (child.Name == Main + "t")
            {
                text.Append(child.Value);
            }
            else if (child.Name == Main + "r" && child.Elements().All(part => part.Name == Main + "rPr" || part.Name == Main + "t"))
            {
                text.AppendJoin(string.Empty, child.Elements(Main + "t").Select(part => part.Value));
            }
            else if (child.Name != Main + "rPh" && child.Name != Main + "phoneticPr")
            {
                throw Unreadable(child.Name.LocalName);
            }
        }

        return Unescape(text.ToString());
    }

    // ST_Xstring (ECMA-376 Part 1, 22.9.2.19) writes a character XML cannot hold as _xHHHH_, and an
    // underscore that would start such a sequence as _x005F_. Excel saves a carriage return so.
    private static string Unescape(string text) =>
        EscapedCharacter().Replace(text, match => ((char)int.Parse(match.Groups[1].ValueSpan, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture)).ToString());

    [GeneratedRegex("_x([0-9A-Fa-f]{4})_", RegexOptions.CultureInvariant)]
    private static partial Regex EscapedCharacter();

    private static int ParseRowNumber(string text) =>
        int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int row) && row is >= 1 and <= CellArea.MaximumRow
            ? row
            : throw new InvalidDataException($"The '{RuleSheet.Name}' sheet has a row numbered '{text}'.");

    private static (int Row, int Column) ParseReference(string text) =>
        !text.Contains(':', StringComparison.Ordinal) && CellArea.TryParse(text, out CellArea? cell)
            ? (cell.FirstRow, cell.FirstColumn)
            : throw new InvalidDataException($"The '{RuleSheet.Name}' sheet has a cell at '{text}'.");

    private static WorkbookRules ReadBinary(string workbookPath, CancellationToken cancellationToken)
    {
        using Package package = Package.Open(workbookPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        XlsbExtractWorkbook workbook = XlsbExtractWorkbook.Read(package, cancellationToken);
        WorkbookSheet[] sheets = [.. workbook.Sheets.Select(sheet => sheet.Info)];
        PackagePart ruleSheet = workbook.Sheets[FindRuleSheet(sheets)].Part!;

        RuleCells<uint> cells = new();
        int row = 0;
        bool inSheetData = false;
        foreach (Biff12Record record in XlsbPackage.ReadRecords(ruleSheet, cancellationToken))
        {
            if (record.Type is XlsbExtractRecords.BeginSheetData or XlsbExtractRecords.EndSheetData)
            {
                inSheetData = record.Type == XlsbExtractRecords.BeginSheetData;
            }
            else if (inSheetData && record.Type == XlsbExtractRecords.RowHeader)
            {
                row = checked((int)record.ReadUInt32(0) + 1);
            }
            else if (inSheetData)
            {
                AddRecord(record, row, cells);
            }
        }

        PackagePart? sharedStrings = XlsbPackage
            .GetRelatedParts(workbook.WorkbookPart, OpenXmlExtractWorkbook.SharedStringsRelationship)
            .SingleOrDefault();
        return new WorkbookRules(
            Array.AsReadOnly(sheets),
            RuleSheetParser.Parse(cells.ToRows(wanted => ReadSharedStrings(sharedStrings, wanted, cancellationToken))));
    }

    private static void AddRecord(Biff12Record record, int row, RuleCells<uint> cells)
    {
        // An unknown record could be a cell, and a rule must not be skipped silently.
        if (XlsbExtractRecords.SheetRole(record.Type) == XlsbSheetRecordRole.Unknown)
        {
            throw XlsbExtractRecords.UnknownRecord(record.Type, $"Sheet '{RuleSheet.Name}'");
        }

        // The result cells of a data table are plain values; only this record says that they are
        // calculated.
        if (record.Type == XlsbExtractRecords.DataTable)
        {
            XlsbCellRange results = XlsbExtractRecords.RangeBox(record);
            if (results.FirstColumn < RuleSheetParser.ColumnCount)
            {
                throw HoldsFormula(checked((int)results.FirstRow + 1), (int)results.FirstColumn + 1);
            }

            return;
        }

        if (!XlsbExtractRecords.IsCell(record.Type) || record.ReadUInt32(0) >= RuleSheetParser.ColumnCount)
        {
            return;
        }

        int column = (int)record.ReadUInt32(0) + 1;
        if (XlsbFormulaCells.IsFormula(record.Type))
        {
            throw HoldsFormula(row, column);
        }

        switch (record.Type)
        {
            case XlsbFormulaCells.CellBlank:
                break;
            case XlsbFormulaCells.CellRk:
                cells.Add(row, column, NumberText(XlsbFormulaCells.ReadRkNumber(record)));
                break;
            case XlsbFormulaCells.CellReal:
                cells.Add(row, column, NumberText(XlsbFormulaCells.ReadRealNumber(record)));
                break;
            case XlsbFormulaCells.CellBoolean:
                record.RequireLength(XlsbFormulaCells.CellLength + 1);
                cells.Add(row, column, BooleanText(record.Data[XlsbFormulaCells.CellLength] != 0));
                break;
            case XlsbFormulaCells.CellString:
                cells.Add(row, column, record.ReadWideString(XlsbFormulaCells.CellLength, out _));
                break;
            case XlsbExtractRecords.CellRichString:
                // The cell, then a RichStr, whose text follows one byte of flags.
                cells.Add(row, column, record.ReadWideString(XlsbFormulaCells.CellLength + 1, out _));
                break;
            case XlsbExtractRecords.CellIsst:
                cells.AddShared(row, column, record.ReadUInt32(XlsbFormulaCells.CellLength));
                break;
            case XlsbFormulaCells.CellError:
                throw HoldsError(row, column);
            default:
                throw new InvalidOperationException($"Record {record.Type} is not a cell this tool reads.");
        }
    }

    private static Dictionary<uint, string> ReadSharedStrings(PackagePart? part, IReadOnlySet<uint> wanted, CancellationToken cancellationToken)
    {
        Dictionary<uint, string> strings = [];
        if (part is null)
        {
            return strings;
        }

        uint index = 0;
        foreach (Biff12Record record in XlsbPackage.ReadRecords(part, cancellationToken))
        {
            if (record.Type != XlsbExtractRecords.SstItem)
            {
                continue;
            }

            if (wanted.Contains(index))
            {
                // A RichStr, whose text follows one byte of flags.
                strings.Add(index, record.ReadWideString(1, out _) ?? string.Empty);
            }

            index++;
        }

        return strings;
    }

    private static int FindRuleSheet(WorkbookSheet[] sheets)
    {
        int position = Array.FindIndex(sheets, sheet => RuleSheet.IsNamed(sheet.Name));
        if (position < 0)
        {
            throw new RuleSheetException($"The workbook has no '{RuleSheet.Name}' sheet, so it has no profiles.");
        }

        return sheets[position].Kind == WorkbookSheetKind.Worksheet
            ? position
            : throw new RuleSheetException($"The '{RuleSheet.Name}' sheet is not a worksheet, so it cannot hold profiles.");
    }

    private static string NumberText(double number) => number.ToString(CultureInfo.InvariantCulture);

    private static string BooleanText(bool value) => value ? "TRUE" : "FALSE";

    private static RuleSheetException HoldsFormula(int row, int column) =>
        RuleSheetException.AtCell(row, column, "holds a formula; type the rule itself instead.");

    private static RuleSheetException HoldsError(int row, int column) =>
        RuleSheetException.AtCell(row, column, "holds an error value.");

    private static ExtractFailureException Unreadable(string element) =>
        ExtractFailureException.Unsupported($"Sheet '{RuleSheet.Name}' has '{element}' among its rows and cells, where this tool reads the rules.");

    private static InvalidDataException MissingSharedString() =>
        new($"A cell of the '{RuleSheet.Name}' sheet uses a shared string the workbook does not have.");

    /// <summary>The filled cells of the rule columns. Blank cells and rows leave no trace.</summary>
    /// <typeparam name="TIndex">How the format numbers its shared strings.</typeparam>
    private sealed class RuleCells<TIndex>
        where TIndex : notnull
    {
        private readonly SortedDictionary<int, string?[]> rows = [];
        private readonly List<(int Row, int Column, TIndex Index)> shared = [];

        public void Add(int row, int column, string? text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            // Such a character does not show in Excel, but the text would not be the rule it looks like.
            if (text.Any(char.IsControl))
            {
                throw RuleSheetException.AtCell(row, column, "holds a line break or another control character; type it again without one.");
            }

            if (!rows.TryGetValue(row, out string?[]? cells))
            {
                cells = new string?[RuleSheetParser.ColumnCount];
                rows.Add(row, cells);
            }

            if (cells[column - 1] is not null)
            {
                throw new InvalidDataException($"The '{RuleSheet.Name}' sheet has cell {CellArea.ColumnName(column)}{row} twice.");
            }

            cells[column - 1] = text;
        }

        public void AddShared(int row, int column, TIndex index) => shared.Add((row, column, index));

        /// <summary>Reads the shared strings in use, then returns the rows in sheet order.</summary>
        public IReadOnlyList<RuleRow> ToRows(Func<IReadOnlySet<TIndex>, Dictionary<TIndex, string>> readSharedStrings)
        {
            if (shared.Count > 0)
            {
                Dictionary<TIndex, string> strings = readSharedStrings(shared.Select(cell => cell.Index).ToHashSet());
                foreach ((int row, int column, TIndex index) in shared)
                {
                    Add(row, column, strings.TryGetValue(index, out string? text) ? text : throw MissingSharedString());
                }
            }

            return [.. rows.Select(row => new RuleRow(row.Key, row.Value))];
        }
    }
}
