namespace XlClean.Core;

using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;
using XlClean.Core.Extract;
using XlClean.Core.Styles;

/// <summary>Removes legacy report names from a staged workbook without retargeting other formulas.</summary>
internal static class MetadataNames
{
    private const string Referenced = "A retained formula uses a report name. Use --keep-metadata.";

    public static (int RemovedNames, bool RemovedPath) Clean(string path, CancellationToken cancellationToken)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        PackagePart part = OpenXmlStyleReader.GetWorkbookPart(package);
        if (part.ContentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase))
        {
            return (CleanXml(package, part, cancellationToken), false);
        }

        List<Biff12Record> records = XlsbPackage.ReadAllRecords(part, cancellationToken);
        bool removedPath = RemoveBinaryPath(records, part);
        int removedNames = records.Any(record =>
            record.Type == XlsbExtractRecords.Name && IsReportName(record.ReadWideString(9, out _)))
            ? CleanBinary(package, part, path, cancellationToken)
            : 0;
        return (removedNames, removedPath);
    }

    private static bool RemoveBinaryPath(List<Biff12Record> records, PackagePart part)
    {
        // [MS-XLSB] Workbook ACABSPATH = BrtACBegin BrtAbsPath15 BrtACEnd.
        int index = records.FindIndex(record => record.Type == 2071);
        if (index < 0)
        {
            return false;
        }

        if (index == 0 || index + 1 == records.Count ||
            records[index - 1].Type != 37 || records[index + 1].Type != 38)
        {
            throw new InvalidDataException("Invalid BrtAbsPath15 group.");
        }

        records.RemoveRange(index - 1, 3);
        if (records.Exists(record => record.Type == 2071))
        {
            throw new InvalidDataException("Multiple BrtAbsPath15 groups.");
        }

        using Stream output = part.GetStream(FileMode.Create, FileAccess.Write);
        foreach (Biff12Record record in records)
        {
            Biff12Writer.Write(output, record);
        }

        return true;
    }

    private static bool IsReportName(string? name) => name?.StartsWith("wrn.", StringComparison.OrdinalIgnoreCase) == true;

    private static int CleanXml(Package package, PackagePart part, CancellationToken cancellationToken)
    {
        XDocument workbook = OpenXmlPartXml.Load(part);
        XNamespace main = workbook.Root!.Name.Namespace;
        XElement? names = workbook.Root.Element(main + "definedNames");
        if (names is null)
        {
            return 0;
        }

        XElement[] obsolete = [.. names.Elements(main + "definedName").Where(name => IsReportName((string?)name.Attribute("name")))];
        if (obsolete.Length == 0)
        {
            return 0;
        }

        HashSet<string> removed = new(obsolete.Select(name => name.Attribute("name")!.Value), StringComparer.OrdinalIgnoreCase);
        obsolete.Remove();
        foreach (XElement name in names.Elements(main + "definedName"))
        {
            CheckReference(name.Value, removed);
        }

        CheckXmlParts(package, part, removed, cancellationToken);
        if (!names.HasElements)
        {
            names.Remove();
        }

        OpenXmlPartXml.Save(part, workbook);
        return obsolete.Length;
    }

    private static void CheckXmlParts(Package package, PackagePart part, HashSet<string> removed, CancellationToken cancellationToken)
    {
        foreach (PackagePart candidate in package.GetParts())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (candidate.Uri == part.Uri ||
                OpenXmlFormulaLocations.ScanDrawingOrControl(candidate, (_, _, formula) => CheckReference(formula, removed), _ => { }) ||
                !candidate.ContentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            using Stream source = candidate.GetStream(FileMode.Open, FileAccess.Read);
            using XmlReader reader = XmlReader.Create(source, OpenXmlPartXml.ScanSettings);
            while (reader.Read())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (reader.NodeType != XmlNodeType.Element)
                {
                    continue;
                }

                string? reference = reader.LocalName switch
                {
                    "cfvo" => reader.GetAttribute("val"),
                    "hyperlink" => reader.GetAttribute("location"),
                    "worksheetSource" or "dataRef" => reader.GetAttribute("name"),
                    "oleObject" => reader.GetAttribute("link"),
                    "controlPr" => reader.GetAttribute("linkedCell") + "," + reader.GetAttribute("listFillRange"),
                    "f" or "formula" or "formula1" or "formula2" or "calculatedColumnFormula" or "totalsRowFormula" => reader.ReadString(),
                    _ => null,
                };
                if (reference != null)
                {
                    CheckReference(reference, removed);
                }
            }
        }
    }

    private static void CheckReference(string formula, HashSet<string> removed)
    {
        if (!formula.Contains("wrn.", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        FormulaReferences references = OpenXmlFormulaScanner.Scan(formula);
        if (references.IsUnreadable || references.CallsIndirect || references.Names.Any(name => removed.Contains(name.Name)))
        {
            throw ExtractFailureException.Unsupported(Referenced);
        }
    }

    private static int CleanBinary(Package package, PackagePart part, string path, CancellationToken cancellationToken)
    {
        // PtgName indexes the entire BrtName list. Removing even an unused entry shifts all
        // following indices, including those in other names, validations and table formulas.
        XlsbExtractWorkbook book = XlsbExtractWorkbook.Read(package, cancellationToken);
        HashSet<string> obsolete = new(book.Names.Select(name => name.Info.Name).Where(IsReportName), StringComparer.OrdinalIgnoreCase);
        CheckXmlParts(package, part, obsolete, cancellationToken);
        NameRenumbering names = new(book, index => IsReportName(book.Names[index].Info.Name));
        foreach (XlsbSheet sheet in book.Sheets)
        {
            Rewrite(sheet.Part ?? throw ExtractFailureException.Unsupported("Cannot verify names in a non-worksheet. Use --keep-metadata."), false);
        }

        foreach (XlsbTable table in book.Tables)
        {
            Rewrite(table.Part, true);
        }

        using Stream destination = part.GetStream(FileMode.Create, FileAccess.Write);
        int index = 0;
        int removed = 0;
        foreach (Biff12Record record in book.Records)
        {
            if (record.Type != XlsbExtractRecords.Name)
            {
                Biff12Writer.Write(destination, record);
                continue;
            }

            XlsbName name = book.Names[index++];
            if (IsReportName(name.Info.Name))
            {
                removed++;
            }
            else
            {
                Biff12Writer.Write(destination, Renumber(record, [name.Formula]));
            }
        }

        return removed;

        Biff12Record Renumber(Biff12Record record, IEnumerable<XlsbFormulaSpan> spans)
        {
            try
            {
                return names.Rewrite(record, spans, requireReadable: true);
            }
            catch (InvalidOperationException)
            {
                throw ExtractFailureException.Unsupported(Referenced);
            }
        }

        void Rewrite(PackagePart target, bool table)
        {
            XlsbSheetExtractor.RewritePart(target, path, (reader, output) =>
            {
                bool changed = false;
                while (reader.TryRead(out Biff12Record record))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (record.Type == XlsbExtractRecords.HLink)
                    {
                        CheckReference(XlsbExtractRecords.Hyperlink(record).Location, obsolete);
                    }

                    XlsbExtractRecords.RequireKnownFutureRecordHeader(record, target.Uri.OriginalString);
                    Biff12Record updated = table
                        ? record.Type switch
                        {
                            XlsbExtractRecords.ListCalculatedColumnFormula or XlsbExtractRecords.ListTotalsRowFormula =>
                                Renumber(record, [XlsbExtractRecords.TableColumnFormula(record)]),
                            _ when XlsbExtractRecords.IsTableRecord(record.Type) => record,
                            _ => throw XlsbExtractRecords.UnknownRecord(record.Type, "Table"),
                        }
                        : XlsbExtractRecords.SheetRole(record.Type) switch
                        {
                            XlsbSheetRecordRole.CellFormula => Renumber(record, [XlsbExtractRecords.CellFormula(record)]),
                            XlsbSheetRecordRole.RangeFormula => Renumber(record, [XlsbExtractRecords.RangeFormula(record)]),
                            XlsbSheetRecordRole.Location => Renumber(record, XlsbExtractRecords.LocationFormulas(record)),
                            XlsbSheetRecordRole.Unknown => throw XlsbExtractRecords.UnknownRecord(record.Type, "Worksheet"),
                            _ => record,
                        };
                    changed |= updated != record;
                    Biff12Writer.Write(output, updated);
                }

                return changed;
            }, cancellationToken);
        }
    }
}
