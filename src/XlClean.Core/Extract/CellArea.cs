namespace XlClean.Core.Extract;

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;

/// <summary>
/// A rectangle of worksheet cells by one-based, inclusive rows and columns: the kept range of a
/// sheet, and the position of anything a worksheet part places on the grid.
/// </summary>
/// <remarks>
/// A whole-column area (<c>A:C</c>) spans every row and a whole-row area (<c>1:10</c>) every
/// column, so all forms compare as plain rectangles.
/// </remarks>
public sealed record CellArea
{
    /// <summary>The last row of a worksheet.</summary>
    public const int MaximumRow = 1_048_576;

    /// <summary>The last column of a worksheet (XFD).</summary>
    public const int MaximumColumn = 16_384;

    /// <summary>Initializes an area from its corners.</summary>
    /// <exception cref="ArgumentOutOfRangeException">A coordinate is outside the worksheet.</exception>
    /// <exception cref="ArgumentException">A first coordinate comes after its last.</exception>
    public CellArea(int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(firstRow, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(lastRow, MaximumRow);
        ArgumentOutOfRangeException.ThrowIfLessThan(firstColumn, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(lastColumn, MaximumColumn);
        if (firstRow > lastRow || firstColumn > lastColumn)
        {
            throw new ArgumentException("The first row and column of an area cannot come after its last.");
        }

        FirstRow = firstRow;
        FirstColumn = firstColumn;
        LastRow = lastRow;
        LastColumn = lastColumn;
    }

    /// <summary>Gets the first row, one-based.</summary>
    public int FirstRow { get; }

    /// <summary>Gets the first column, one-based.</summary>
    public int FirstColumn { get; }

    /// <summary>Gets the last row, one-based and inclusive.</summary>
    public int LastRow { get; }

    /// <summary>Gets the last column, one-based and inclusive.</summary>
    public int LastColumn { get; }

    /// <summary>Gets the area of one cell.</summary>
    public static CellArea Cell(int row, int column) => new(row, column, row, column);

    /// <summary>
    /// Parses <c>A1</c>, <c>A1:B2</c>, <c>A:C</c>, or <c>1:10</c>, with the corners in either
    /// order and without <c>$</c>. Column letters are read ignoring case.
    /// </summary>
    /// <exception cref="FormatException">The text is none of those forms or leaves the worksheet.</exception>
    public static CellArea Parse(string text) =>
        TryParse(text, out CellArea? area)
            ? area
            : throw new FormatException($"'{text}' is not a cell area such as A1, A1:B2, A:C, or 1:10.");

    /// <summary>Parses an area as <see cref="Parse"/> does, without throwing.</summary>
    public static bool TryParse(string? text, [NotNullWhen(true)] out CellArea? area)
    {
        area = null;
        if (string.IsNullOrEmpty(text))
        {
            return false;
        }

        int colon = text.IndexOf(':', StringComparison.Ordinal);
        if (colon < 0)
        {
            if (TryParseCorner(text, out int row, out int column) && row > 0 && column > 0)
            {
                area = Cell(row, column);
            }

            return area is not null;
        }

        if (!TryParseCorner(text[..colon], out int firstRow, out int firstColumn) ||
            !TryParseCorner(text[(colon + 1)..], out int lastRow, out int lastColumn))
        {
            return false;
        }

        // Both corners must be of one kind: cells, columns only, or rows only.
        bool cells = firstRow > 0 && firstColumn > 0 && lastRow > 0 && lastColumn > 0;
        bool columns = firstRow == 0 && lastRow == 0 && firstColumn > 0 && lastColumn > 0;
        bool rows = firstColumn == 0 && lastColumn == 0 && firstRow > 0 && lastRow > 0;
        if (cells)
        {
            area = new CellArea(Math.Min(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstRow, lastRow), Math.Max(firstColumn, lastColumn));
        }
        else if (columns)
        {
            area = new CellArea(1, Math.Min(firstColumn, lastColumn), MaximumRow, Math.Max(firstColumn, lastColumn));
        }
        else if (rows)
        {
            area = new CellArea(Math.Min(firstRow, lastRow), 1, Math.Max(firstRow, lastRow), MaximumColumn);
        }

        return area is not null;
    }

    /// <summary>The column letters of a one-based column number (1 is A, 16384 is XFD).</summary>
    public static string ColumnName(int column)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(column, MaximumColumn);
        StringBuilder letters = new();
        while (column > 0)
        {
            column--;
            letters.Insert(0, (char)('A' + (column % 26)));
            column /= 26;
        }

        return letters.ToString();
    }

    /// <summary>Gets a value indicating whether the cell lies in this area.</summary>
    public bool Contains(int row, int column) =>
        row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;

    /// <summary>Gets a value indicating whether every cell of <paramref name="other"/> lies in this area.</summary>
    public bool Contains(CellArea other)
    {
        ArgumentNullException.ThrowIfNull(other);
        return other.FirstRow >= FirstRow && other.LastRow <= LastRow &&
            other.FirstColumn >= FirstColumn && other.LastColumn <= LastColumn;
    }

    /// <summary>Gets a value indicating whether the two areas share a cell.</summary>
    public bool Intersects(CellArea other)
    {
        ArgumentNullException.ThrowIfNull(other);
        return other.FirstRow <= LastRow && other.LastRow >= FirstRow &&
            other.FirstColumn <= LastColumn && other.LastColumn >= FirstColumn;
    }

    /// <summary>The smallest area that holds both areas.</summary>
    public CellArea Union(CellArea other)
    {
        ArgumentNullException.ThrowIfNull(other);
        return new CellArea(
            Math.Min(FirstRow, other.FirstRow),
            Math.Min(FirstColumn, other.FirstColumn),
            Math.Max(LastRow, other.LastRow),
            Math.Max(LastColumn, other.LastColumn));
    }

    /// <summary>Formats the area as <c>A1:B2</c>, also for one cell and for whole columns or rows.</summary>
    public override string ToString() =>
        string.Create(
            CultureInfo.InvariantCulture,
            $"{ColumnName(FirstColumn)}{FirstRow}:{ColumnName(LastColumn)}{LastRow}");

    /// <summary>
    /// Parses a space-separated list of areas, as a worksheet's <c>sqref</c> attribute stores the
    /// cells a conditional format or a validation applies to.
    /// </summary>
    internal static bool TryParseList(string? text, [NotNullWhen(true)] out IReadOnlyList<CellArea>? areas)
    {
        areas = null;
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }

        List<CellArea> parsed = [];
        foreach (string part in text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (!TryParse(part, out CellArea? area))
            {
                return false;
            }

            parsed.Add(area);
        }

        areas = parsed.AsReadOnly();
        return true;
    }

    /// <summary>The smallest area that holds every area of a non-empty list.</summary>
    internal static CellArea Hull(IReadOnlyList<CellArea> areas) => areas.Skip(1).Aggregate(areas[0], (hull, area) => hull.Union(area));

    // Letters then digits, either part optional; a missing part reads as 0. No '$', no leading
    // zero in the row, and both parts inside the worksheet.
    private static bool TryParseCorner(string text, out int row, out int column)
    {
        row = 0;
        column = 0;
        int index = 0;
        while (index < text.Length && char.IsAsciiLetter(text[index]))
        {
            if (index == 3)
            {
                return false;
            }

            column = (column * 26) + (char.ToUpperInvariant(text[index]) - 'A' + 1);
            index++;
        }

        int digits = index;
        while (index < text.Length && char.IsAsciiDigit(text[index]))
        {
            if (index - digits == 7 || (index == digits && text[index] == '0'))
            {
                return false;
            }

            row = (row * 10) + (text[index] - '0');
            index++;
        }

        return index == text.Length && index > 0 && column <= MaximumColumn && row <= MaximumRow;
    }
}
