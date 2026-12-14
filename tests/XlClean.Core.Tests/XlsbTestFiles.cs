namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.IO.Packaging;
using XlClean.Core.Extract;

/// <summary>Reads and edits the records of Excel-saved .xlsb fixtures for tests.</summary>
internal static class XlsbTestFiles
{
    public const string WorkbookUri = "/xl/workbook.bin";

    /// <summary>Copies a fixture from Fixtures/ into <paramref name="directory"/>.</summary>
    public static string Copy(string fixture, string directory, string? name = null)
    {
        string path = Path.Combine(directory, name ?? fixture);
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture), path);
        return path;
    }

    public static List<Biff12Record> Records(string path, string partUri)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return XlsbPackage.ReadAllRecords(package.GetPart(new Uri(partUri, UriKind.Relative)), CancellationToken.None);
    }

    public static void Edit(string path, string partUri, Func<List<Biff12Record>, IEnumerable<Biff12Record>> edit)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        PackagePart part = package.GetPart(new Uri(partUri, UriKind.Relative));
        List<Biff12Record> records = XlsbPackage.ReadAllRecords(part, CancellationToken.None);
        Biff12Record[] edited = [.. edit(records)];
        using Stream stream = part.GetStream(FileMode.Create, FileAccess.Write);
        foreach (Biff12Record record in edited)
        {
            Biff12Writer.Write(stream, record);
        }
    }

    /// <summary>Opens the workbook structure the extraction reads.</summary>
    public static T Workbook<T>(string path, Func<XlsbExtractWorkbook, T> read)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return read(XlsbExtractWorkbook.Read(package, CancellationToken.None));
    }

    public static string SheetUri(string path, string sheet) =>
        Workbook(path, workbook => workbook.Sheets.Single(candidate => candidate.Name == sheet).Part!.Uri.OriginalString);

    public static string[] SheetNames(string path) => Workbook(path, workbook => workbook.Sheets.Select(sheet => sheet.Name).ToArray());

    public static string[] DefinedNames(string path) =>
        Workbook(path, workbook => workbook.Names
            .Select(name => name.Info.LocalSheet is int local ? $"{workbook.Sheets[local].Name}!{name.Info.Name}" : name.Info.Name)
            .ToArray());

    /// <summary>The cell records of a sheet, by A1 reference.</summary>
    public static Dictionary<string, Biff12Record> Cells(string path, string sheet)
    {
        Dictionary<string, Biff12Record> cells = new(StringComparer.Ordinal);
        uint row = 0;
        foreach (Biff12Record record in Records(path, SheetUri(path, sheet)))
        {
            if (record.Type == 0)
            {
                row = record.ReadUInt32(0);
            }
            else if (record.Type is >= 1 and <= 11 or 62)
            {
                cells[Reference(row, record.ReadUInt32(0))] = record;
            }
        }

        return cells;
    }

    /// <summary>The cell and the index of its record in the sheet part.</summary>
    public static int CellIndex(List<Biff12Record> records, string reference)
    {
        uint row = 0;
        for (int index = 0; index < records.Count; index++)
        {
            if (records[index].Type == 0)
            {
                row = records[index].ReadUInt32(0);
            }
            else if (records[index].Type is >= 1 and <= 11 or 62 && Reference(row, records[index].ReadUInt32(0)) == reference)
            {
                return index;
            }
        }

        throw new InvalidOperationException($"Cell {reference} is not in the sheet.");
    }

    public static double Number(Biff12Record cell) => BinaryPrimitives.ReadDoubleLittleEndian(cell.Data.AsSpan(8));

    public static XlsbTokens Tokens(Biff12Record formula) =>
        XlsbTokens.Walk(XlsbExtractRecords.CellFormula(formula).Tokens(formula));

    public static string Reference(uint row, uint column)
    {
        string letters = string.Empty;
        for (uint value = column + 1; value > 0; value = (value - 1) / 26)
        {
            letters = (char)('A' + ((value - 1) % 26)) + letters;
        }

        return letters + (row + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    public static bool PartExists(string path, string partUri)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return package.PartExists(new Uri(partUri, UriKind.Relative));
    }

    public static void AddPart(string path, string partUri, string contentType, string? relationshipType, string? sourceUri, byte[] content)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Uri uri = new(partUri, UriKind.Relative);
        PackagePart part = package.CreatePart(uri, contentType);
        using (Stream stream = part.GetStream(FileMode.Create, FileAccess.Write))
        {
            stream.Write(content);
        }

        if (relationshipType is null)
        {
            return;
        }

        if (sourceUri is null)
        {
            package.CreateRelationship(uri, TargetMode.Internal, relationshipType);
        }
        else
        {
            package.GetPart(new Uri(sourceUri, UriKind.Relative)).CreateRelationship(uri, TargetMode.Internal, relationshipType);
        }
    }
}
