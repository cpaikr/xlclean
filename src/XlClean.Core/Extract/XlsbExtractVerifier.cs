namespace XlClean.Core.Extract;

using System.IO.Packaging;

/// <summary>
/// Proves that an extracted .xlsb package holds exactly the kept sheets of its source, unchanged
/// apart from frozen formulas, renumbered names, and remapped shared strings, and that nothing it
/// keeps reads what was removed.
/// </summary>
/// <remarks>
/// <para>
/// Workbook: the output's sheets are the requested ones, in source order, on their source parts;
/// no part of a removed sheet remains; no part was added; every part outside the workbook part,
/// the kept worksheets and their tables, the shared-string table, and the extended properties is
/// byte-identical, with the same or fewer relationships. Defined names are the source names minus
/// the deleted ones, in order. No link to another workbook remains, every Xti is valid, and every
/// kept pivot table's cache id resolves.
/// </para>
/// <para>
/// Cells: each kept worksheet is streamed beside its source. Every record is identical, or is a
/// formula cell that became exactly its saved value, or is a range definition, data table, or
/// cell-metadata record that was dropped with the cells that used it, or is a shared-string cell
/// whose string has the same content, or holds formulas that mean the same thing. Cell metadata
/// may go only with the frozen formula it precedes. The output's shared and array formulas are
/// then re-read on their own: each range record follows a kept formula cell in its range, and
/// each PtgExp cell names such a cell and lies in its range. Dropped table formula definitions
/// match the reported count, and no web-publish item remains.
/// </para>
/// <para>
/// "The same thing" is checked token by token: every byte is equal except name indices; every
/// sheet token names the same sheets by name in both workbooks, and its source span covers no
/// removed sheet by source position, so a span that lost a middle sheet fails; every name token
/// names the same name and scope. Each kept formula is then re-read from the output alone: it must
/// resolve fully, read no other workbook, and as a cell formula call no INDIRECT.
/// </para>
/// </remarks>
internal static class XlsbExtractVerifier
{
    private const string ExternalLinkContentType = "application/vnd.ms-excel.externalLink";

    public static void Verify(
        string sourcePath,
        string outputPath,
        IReadOnlyList<string> sheetNames,
        SheetExtractionChanges changes,
        CancellationToken cancellationToken)
    {
        using Package source = Package.Open(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read);
        using Package output = Package.Open(outputPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        XlsbExtractWorkbook sourceBook = XlsbExtractWorkbook.Read(source, cancellationToken);
        XlsbExtractWorkbook outputBook;
        try
        {
            outputBook = XlsbExtractWorkbook.Read(output, cancellationToken);
        }
        catch (Exception exception) when (exception is InvalidDataException or ExtractFailureException)
        {
            throw new ExtractVerificationException($"The output cannot be read: {exception.Message}");
        }

        HashSet<string> requested = new(sheetNames, StringComparer.OrdinalIgnoreCase);
        XlsbSheet[] keptSource = [.. sourceBook.Sheets.Where(sheet => requested.Contains(sheet.Name))];
        bool[] removed = [.. sourceBook.Sheets.Select(sheet => !requested.Contains(sheet.Name))];
        CompareSheetLists(sourceBook, outputBook, keptSource, output);

        HashSet<int> keptPositions = [.. keptSource.Select(sheet => sheet.Position)];
        XlsbTable[] keptTables = [.. sourceBook.Tables.Where(table => keptPositions.Contains(table.Sheet))];
        PackagePart? sourceStrings = SharedStringsPart(sourceBook);
        PackagePart? outputStrings = SharedStringsPart(outputBook);
        HashSet<Uri> rewritten = [sourceBook.WorkbookPart.Uri, .. keptSource.Select(sheet => sheet.Part!.Uri), .. keptTables.Select(table => table.Part.Uri)];
        if (sourceStrings is not null)
        {
            rewritten.Add(sourceStrings.Uri);
        }

        HashSet<Uri> relationshipsMayShrink = [sourceBook.WorkbookPart.Uri, .. keptSource.Select(sheet => sheet.Part!.Uri)];
        ComparePackageStructure(source, output, rewritten, relationshipsMayShrink);
        CheckLinks(output, outputBook, sourceBook, changes);

        ExtractTaintModel outputModel = outputBook.CreateModel([]);
        FormulaComparer formulas = new(sourceBook, outputBook, outputModel, removed);
        CompareNames(sourceBook, outputBook, formulas, changes);

        byte[][] sourceStringTable = LoadStrings(sourceStrings, cancellationToken);
        byte[][] outputStringTable = LoadStrings(outputStrings, cancellationToken);
        HashSet<uint> usedOutputStrings = [];
        int frozen = 0;
        for (int index = 0; index < keptSource.Length; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            frozen += CompareWorksheet(
                keptSource[index],
                outputBook.Sheets[index],
                sourceStringTable,
                outputStringTable,
                usedOutputStrings,
                formulas,
                cancellationToken);
            CheckBinaryIndex(keptSource[index], outputBook.Sheets[index]);
        }

        if (frozen != changes.FrozenFormulas)
        {
            throw new ExtractVerificationException(
                $"{frozen} formulas were frozen, but the extraction reported {changes.FrozenFormulas}.");
        }

        if (usedOutputStrings.Count != outputStringTable.Length)
        {
            throw new ExtractVerificationException(
                $"The shared-string table keeps {outputStringTable.Length - usedOutputStrings.Count} strings no kept cell uses.");
        }

        int removedTableFormulas = 0;
        foreach (XlsbTable table in keptTables)
        {
            XlsbTable outputTable = outputBook.Tables.SingleOrDefault(candidate => candidate.Part.Uri == table.Part.Uri) ??
                throw new ExtractVerificationException($"Table '{table.DisplayName}' is missing.");
            removedTableFormulas += CompareTable(table, outputTable, formulas, cancellationToken);
        }

        if (outputBook.Tables.Count != keptTables.Length)
        {
            throw new ExtractVerificationException("The output has tables its kept sheets did not have.");
        }

        if (removedTableFormulas != changes.RemovedTableFormulaDefinitions)
        {
            throw new ExtractVerificationException(
                $"{removedTableFormulas} table formula definitions were removed, but the extraction reported {changes.RemovedTableFormulaDefinitions}.");
        }

        if (outputBook.Records.Any(record => record.Type == XlsbExtractRecords.BeginWebPubItems))
        {
            throw new ExtractVerificationException("Web-publish items remain in the workbook part.");
        }

        CheckPivotCaches(outputBook, cancellationToken);
        CheckViews(outputBook);
    }

    private static void CompareSheetLists(XlsbExtractWorkbook source, XlsbExtractWorkbook output, XlsbSheet[] kept, Package outputPackage)
    {
        if (output.Sheets.Count != kept.Length)
        {
            throw new ExtractVerificationException($"The output has {output.Sheets.Count} sheets; {kept.Length} were kept.");
        }

        for (int index = 0; index < kept.Length; index++)
        {
            XlsbSheet expected = kept[index];
            XlsbSheet actual = output.Sheets[index];
            if (!string.Equals(expected.Name, actual.Name, StringComparison.Ordinal) ||
                actual.Kind != WorkbookSheetKind.Worksheet ||
                expected.Visible != actual.Visible ||
                !string.Equals(expected.RelationshipId, actual.RelationshipId, StringComparison.Ordinal) ||
                actual.Part?.Uri != expected.Part!.Uri)
            {
                throw new ExtractVerificationException($"Sheet {index + 1} of the output is not the kept sheet '{expected.Name}'.");
            }
        }

        foreach (XlsbSheet sheet in source.Sheets.Where(sheet => !kept.Contains(sheet) && sheet.Part is not null))
        {
            if (outputPackage.PartExists(sheet.Part!.Uri))
            {
                throw new ExtractVerificationException($"The part of removed sheet '{sheet.Name}' remains.");
            }
        }
    }

    private static void ComparePackageStructure(Package source, Package output, HashSet<Uri> rewritten, HashSet<Uri> relationshipsMayShrink)
    {
        if (!SameRelationships(source.GetRelationships(), output.GetRelationships(), subset: true))
        {
            throw new ExtractVerificationException("The package relationships changed.");
        }

        HashSet<Uri> sourceReachable = OpenXmlExtractWorkbook.ReachableParts(source);
        HashSet<Uri> outputReachable = OpenXmlExtractWorkbook.ReachableParts(output);
        foreach (PackagePart outputPart in output.GetParts())
        {
            if (PackUriHelper.IsRelationshipPartUri(outputPart.Uri))
            {
                continue;
            }

            if (!source.PartExists(outputPart.Uri))
            {
                throw new ExtractVerificationException($"Part '{outputPart.Uri}' was added.");
            }

            PackagePart sourcePart = source.GetPart(outputPart.Uri);
            if (!string.Equals(sourcePart.ContentType, outputPart.ContentType, StringComparison.Ordinal))
            {
                throw new ExtractVerificationException($"Part '{outputPart.Uri}' changed content type.");
            }

            if (!SameRelationships(sourcePart.GetRelationships(), outputPart.GetRelationships(), relationshipsMayShrink.Contains(outputPart.Uri)))
            {
                throw new ExtractVerificationException($"The relationships of part '{outputPart.Uri}' changed.");
            }

            // The extended properties lose their sheet-title list.
            bool extendedProperties = outputPart.ContentType.EndsWith("extended-properties+xml", StringComparison.OrdinalIgnoreCase);
            if (!rewritten.Contains(outputPart.Uri) && !extendedProperties && !SameBytes(sourcePart, outputPart))
            {
                throw new ExtractVerificationException($"Part '{outputPart.Uri}' changed.");
            }

            if (!outputReachable.Contains(outputPart.Uri) && sourceReachable.Contains(outputPart.Uri))
            {
                throw new ExtractVerificationException($"Part '{outputPart.Uri}' is left behind with nothing referring to it.");
            }
        }
    }

    private static void CheckLinks(Package output, XlsbExtractWorkbook outputBook, XlsbExtractWorkbook sourceBook, SheetExtractionChanges changes)
    {
        if (outputBook.SupportingLinks.Any(link => link.Kind == XlsbSupportingLinkKind.ExternalWorkbook) ||
            outputBook.WorkbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.ExternalLinkRelationship).Any() ||
            output.GetParts().Any(part => string.Equals(part.ContentType, ExternalLinkContentType, StringComparison.OrdinalIgnoreCase)))
        {
            throw new ExtractVerificationException("A link to another workbook remains.");
        }

        int sourceLinks = sourceBook.SupportingLinks.Count(link => link.Kind == XlsbSupportingLinkKind.ExternalWorkbook);
        if (sourceLinks != changes.RemovedExternalLinks)
        {
            throw new ExtractVerificationException(
                $"The source links to {sourceLinks} other workbooks, but the extraction reported {changes.RemovedExternalLinks} removed.");
        }

        for (int index = 0; index < outputBook.Xtis.Count; index++)
        {
            (XlsbSupportingLinkKind? kind, int first, int last) = outputBook.ResolveXti(index);
            bool valid = kind switch
            {
                null => false,
                XlsbSupportingLinkKind.Self => outputBook.IsSheetRange(first, last) ||
                    (first == last && first is XlsbXti.SheetNotFound or XlsbXti.WorkbookLevel),
                _ => true,
            };
            if (!valid)
            {
                throw new ExtractVerificationException($"Xti {index} of the output names sheets that do not exist.");
            }
        }
    }

    private static void CompareNames(XlsbExtractWorkbook source, XlsbExtractWorkbook output, FormulaComparer formulas, SheetExtractionChanges changes)
    {
        int next = 0;
        int removed = 0;
        foreach (XlsbName name in source.Names)
        {
            if (next < output.Names.Count && formulas.SameName(name, output.Names[next]))
            {
                formulas.Compare(
                    $"defined name '{name.Info.Name}'",
                    source.Records[name.RecordIndex],
                    [name.Formula],
                    output.Records[output.Names[next].RecordIndex],
                    [output.Names[next].Formula],
                    output.Names[next].Info.LocalSheet,
                    isCell: false,
                    maskedOffsets: [5]);
                next++;
            }
            else
            {
                removed++;
            }
        }

        if (next != output.Names.Count)
        {
            throw new ExtractVerificationException($"Defined name '{output.Names[next].Info.Name}' is not a source name in source order.");
        }

        if (removed != changes.RemovedDefinedNames)
        {
            throw new ExtractVerificationException(
                $"{removed} defined names were deleted, but the extraction reported {changes.RemovedDefinedNames}.");
        }
    }

    // A binary index holds offsets into its sheet stream, so it may stay only with an unchanged stream.
    private static void CheckBinaryIndex(XlsbSheet sourceSheet, XlsbSheet outputSheet)
    {
        if (!outputSheet.Part!.GetRelationshipsByType(XlsbSheetExtractor.BinaryIndexRelationship).Any())
        {
            return;
        }

        if (!SameBytes(sourceSheet.Part!, outputSheet.Part))
        {
            throw new ExtractVerificationException($"Sheet '{sourceSheet.Name}' changed but kept its binary index.");
        }
    }

    // Returns the formulas frozen in the sheet: cells that became values and dropped data tables.
    private static int CompareWorksheet(
        XlsbSheet sourceSheet,
        XlsbSheet outputSheet,
        byte[][] sourceStrings,
        byte[][] outputStrings,
        HashSet<uint> usedOutputStrings,
        FormulaComparer formulas,
        CancellationToken cancellationToken)
    {
        string where = $"sheet '{sourceSheet.Name}'";
        using Stream sourceStream = sourceSheet.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using Stream outputStream = outputSheet.Part!.GetStream(FileMode.Open, FileAccess.Read);
        Biff12Reader sourceReader = new(new BufferedStream(sourceStream));
        Biff12Reader outputReader = new(new BufferedStream(outputStream));
        bool hasOutput = outputReader.TryRead(out Biff12Record actual);

        SharedFormulaStructure structure = new(where);
        int frozen = 0;
        bool droppedCellMeta = false;
        long count = 0;
        while (sourceReader.TryRead(out Biff12Record expected))
        {
            if (++count % 4096 == 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
            }

            XlsbSheetRecordRole role = XlsbExtractRecords.SheetRole(expected.Type);
            bool sameType = hasOutput && actual.Type == expected.Type;

            // Records the extraction may drop: cell metadata of a frozen formula, the definition
            // of a frozen shared or array range, and a data table. A range record directly follows
            // a cell record, which the output always keeps, so a dropped one is never confused with
            // the next range.
            if (!sameType || (role == XlsbSheetRecordRole.RangeFormula && XlsbExtractRecords.RangeBox(actual) != XlsbExtractRecords.RangeBox(expected)))
            {
                switch (expected.Type)
                {
                    case XlsbExtractRecords.CellMeta when !droppedCellMeta:
                        droppedCellMeta = true;
                        continue;
                    case XlsbExtractRecords.SharedFormula or XlsbExtractRecords.ArrayFormula when !droppedCellMeta:
                        continue;
                    case XlsbExtractRecords.DataTable when !droppedCellMeta:
                        frozen++;
                        continue;
                }
            }

            bool frozenCell = false;
            if (role == XlsbSheetRecordRole.CellFormula && hasOutput && XlsbFormulaCells.IsFormula(actual.Type))
            {
                if (!sameType)
                {
                    throw new ExtractVerificationException($"In {where}, a kept formula cell changed its record type.");
                }

                XlsbFormulaSpan span = XlsbExtractRecords.CellFormula(actual);
                formulas.Compare(where, expected, [XlsbExtractRecords.CellFormula(expected)], actual, [span], outputSheet.Position, isCell: true);
            }
            else if (role == XlsbSheetRecordRole.CellFormula)
            {
                Biff12Record value = XlsbFormulaCells.ToValueRecord(expected);
                if (!hasOutput || actual.Type != value.Type || !actual.Data.AsSpan().SequenceEqual(value.Data))
                {
                    throw new ExtractVerificationException($"In {where}, a formula cell is neither kept nor its saved value.");
                }

                frozen++;
                frozenCell = true;
            }
            else if (!hasOutput || !sameType)
            {
                throw new ExtractVerificationException($"In {where}, binary record {expected.Type} is missing or out of order.");
            }
            else
            {
                switch (role)
                {
                    case XlsbSheetRecordRole.RangeFormula:
                        formulas.Compare(where, expected, [XlsbExtractRecords.RangeFormula(expected)], actual, [XlsbExtractRecords.RangeFormula(actual)], outputSheet.Position, isCell: true);
                        break;

                    case XlsbSheetRecordRole.SharedStringCell:
                        uint sourceIndex = expected.ReadUInt32(8);
                        uint outputIndex = actual.ReadUInt32(8);
                        if (expected.Data.Length != 12 || actual.Data.Length != 12 ||
                            !expected.Data.AsSpan(0, 8).SequenceEqual(actual.Data.AsSpan(0, 8)) ||
                            sourceIndex >= sourceStrings.Length || outputIndex >= outputStrings.Length ||
                            !sourceStrings[sourceIndex].AsSpan().SequenceEqual(outputStrings[outputIndex]))
                        {
                            throw new ExtractVerificationException($"In {where}, a shared-string cell changed.");
                        }

                        usedOutputStrings.Add(outputIndex);
                        break;

                    case XlsbSheetRecordRole.Location:
                        formulas.Compare(where, expected, XlsbExtractRecords.LocationFormulas(expected), actual, XlsbExtractRecords.LocationFormulas(actual), outputSheet.Position, isCell: false);
                        break;

                    default:
                        if (!expected.Data.AsSpan().SequenceEqual(actual.Data))
                        {
                            throw new ExtractVerificationException($"In {where}, binary record {expected.Type} changed.");
                        }

                        break;
                }
            }

            // Cell metadata goes only with the cell it precedes, past any value metadata, when that
            // cell is a frozen formula.
            if (droppedCellMeta && expected.Type == XlsbExtractRecords.ValueMeta)
            {
                structure.Read(actual);
                hasOutput = outputReader.TryRead(out actual);
                continue;
            }

            if (droppedCellMeta && !frozenCell)
            {
                throw new ExtractVerificationException($"In {where}, cell metadata was dropped before a cell that was not frozen.");
            }

            droppedCellMeta = false;
            structure.Read(actual);
            hasOutput = outputReader.TryRead(out actual);
        }

        if (droppedCellMeta)
        {
            throw new ExtractVerificationException($"In {where}, cell metadata was dropped at the end of the sheet.");
        }

        if (hasOutput)
        {
            throw new ExtractVerificationException($"In {where}, the output has records the source does not.");
        }

        structure.Finish();
        return frozen;
    }

    // Returns the column formula definitions the output dropped.
    private static int CompareTable(XlsbTable source, XlsbTable output, FormulaComparer formulas, CancellationToken cancellationToken)
    {
        string where = $"table '{source.DisplayName}'";
        List<Biff12Record> expected = XlsbPackage.ReadAllRecords(source.Part, cancellationToken);
        List<Biff12Record> actual = XlsbPackage.ReadAllRecords(output.Part, cancellationToken);
        int next = 0;
        int dropped = 0;
        foreach (Biff12Record record in expected)
        {
            bool formula = record.Type is XlsbExtractRecords.ListCalculatedColumnFormula or XlsbExtractRecords.ListTotalsRowFormula;
            if (next >= actual.Count || actual[next].Type != record.Type)
            {
                if (formula)
                {
                    dropped++;
                    continue;
                }

                throw new ExtractVerificationException($"In {where}, binary record {record.Type} is missing or out of order.");
            }

            if (formula)
            {
                formulas.Compare(where, record, [XlsbExtractRecords.TableColumnFormula(record)], actual[next], [XlsbExtractRecords.TableColumnFormula(actual[next])], output.Sheet, isCell: true);
            }
            else if (!record.Data.AsSpan().SequenceEqual(actual[next].Data))
            {
                throw new ExtractVerificationException($"In {where}, binary record {record.Type} changed.");
            }

            next++;
        }

        if (next != actual.Count)
        {
            throw new ExtractVerificationException($"In {where}, the output has records the source does not.");
        }

        return dropped;
    }

    private static void CheckPivotCaches(XlsbExtractWorkbook output, CancellationToken cancellationToken)
    {
        Dictionary<uint, string?> caches = [];
        foreach (Biff12Record record in output.Records.Where(record => record.Type == XlsbExtractRecords.BeginPivotCacheId))
        {
            caches[record.ReadUInt32(0)] = record.ReadWideString(4, out _);
        }

        foreach (XlsbSheet sheet in output.Sheets)
        {
            foreach (PackagePart pivotTable in XlsbPackage.GetRelatedParts(sheet.Part!, XlsbExtractWorkbook.PivotTableRelationship))
            {
                uint cache = XlsbPivotTables.CacheId(pivotTable, cancellationToken);
                if (!caches.TryGetValue(cache, out string? relationshipId) || relationshipId is null ||
                    !output.WorkbookPart.RelationshipExists(relationshipId) ||
                    XlsbPackage.GetRelatedPart(output.WorkbookPart, relationshipId, XlsbExtractWorkbook.PivotCacheDefinitionRelationship) is null)
                {
                    throw new ExtractVerificationException($"A pivot table on sheet '{sheet.Name}' uses pivot cache {cache}, which the output does not have.");
                }
            }
        }
    }

    private static void CheckViews(XlsbExtractWorkbook output)
    {
        foreach (Biff12Record view in output.Records.Where(record => record.Type == XlsbExtractRecords.BookView))
        {
            foreach (int offset in new[] { 20, 24 })
            {
                uint position = view.ReadUInt32(offset);
                if (position >= output.Sheets.Count || !output.Sheets[(int)position].Visible)
                {
                    throw new ExtractVerificationException("A workbook view shows a sheet the output does not have or hides.");
                }
            }
        }
    }

    private static PackagePart? SharedStringsPart(XlsbExtractWorkbook workbook) =>
        XlsbPackage.GetRelatedParts(workbook.WorkbookPart, OpenXmlExtractWorkbook.SharedStringsRelationship).SingleOrDefault();

    private static byte[][] LoadStrings(PackagePart? part, CancellationToken cancellationToken) =>
        part is null
            ? []
            : [.. XlsbPackage.ReadAllRecords(part, cancellationToken)
                .Where(record => record.Type == XlsbExtractRecords.SstItem)
                .Select(record => record.Data)];

    private static bool SameRelationships(PackageRelationshipCollection source, PackageRelationshipCollection output, bool subset)
    {
        static string Describe(PackageRelationship relationship) =>
            $"{relationship.Id}|{relationship.RelationshipType}|{relationship.TargetUri.OriginalString}|{relationship.TargetMode}";

        HashSet<string> expected = [.. source.Select(Describe)];
        string[] actual = [.. output.Select(Describe)];
        return actual.All(expected.Contains) && (subset || actual.Length == expected.Count);
    }

    private static bool SameBytes(PackagePart source, PackagePart output)
    {
        using Stream first = source.GetStream(FileMode.Open, FileAccess.Read);
        using Stream second = output.GetStream(FileMode.Open, FileAccess.Read);
        byte[] firstBuffer = new byte[81920];
        byte[] secondBuffer = new byte[81920];
        while (true)
        {
            int firstRead = first.ReadAtLeast(firstBuffer, firstBuffer.Length, throwOnEndOfStream: false);
            int secondRead = second.ReadAtLeast(secondBuffer, secondBuffer.Length, throwOnEndOfStream: false);
            if (firstRead != secondRead || !firstBuffer.AsSpan(0, firstRead).SequenceEqual(secondBuffer.AsSpan(0, secondRead)))
            {
                return false;
            }

            if (firstRead == 0)
            {
                return true;
            }
        }
    }

    /// <summary>
    /// Re-reads the shared and array formulas of an output sheet on their own, without the
    /// transform's plan: every range record directly follows a formula cell it belongs to, and
    /// every PtgExp cell names such a cell whose range covers it ([MS-XLSB] 2.5.98.40).
    /// </summary>
    internal sealed class SharedFormulaStructure(string where)
    {
        private readonly Dictionary<(uint Row, uint Column), XlsbCellRange> ranges = [];
        private readonly List<(uint Row, uint Column, (uint Row, uint Column) Anchor)> members = [];
        private uint row;
        private (uint Row, uint Column)? previousFormula;

        public void Read(Biff12Record record)
        {
            (uint Row, uint Column)? formulaCell = previousFormula;
            previousFormula = null;
            if (record.Type == XlsbExtractRecords.RowHeader)
            {
                row = record.ReadUInt32(0);
            }
            else if (XlsbFormulaCells.IsFormula(record.Type))
            {
                XlsbFormulaSpan span = XlsbExtractRecords.CellFormula(record);
                uint column = record.ReadUInt32(0);
                if (XlsbTokens.Walk(span.Tokens(record)).SharedRow is uint anchorRow)
                {
                    members.Add((row, column, (anchorRow, XlsbSheetExtractor.SharedColumn(record, span))));
                }

                previousFormula = (row, column);
            }
            else if (record.Type is XlsbExtractRecords.SharedFormula or XlsbExtractRecords.ArrayFormula)
            {
                if (formulaCell is not { } anchor || !XlsbExtractRecords.RangeBelongsTo(record, anchor) ||
                    !ranges.TryAdd(anchor, XlsbExtractRecords.RangeBox(record)))
                {
                    throw new ExtractVerificationException(
                        $"In {where}, a shared or array formula does not directly follow a kept formula cell in its range.");
                }
            }
        }

        public void Finish()
        {
            foreach ((uint memberRow, uint memberColumn, (uint, uint) anchor) in members)
            {
                if (!ranges.TryGetValue(anchor, out XlsbCellRange box) || !box.Contains(memberRow, memberColumn))
                {
                    throw new ExtractVerificationException(
                        $"In {where}, a kept cell shares a formula whose definition was removed or does not cover it.");
                }
            }
        }
    }

    /// <summary>Checks that kept formulas mean in the output what they meant in the source.</summary>
    private sealed class FormulaComparer(
        XlsbExtractWorkbook source,
        XlsbExtractWorkbook output,
        ExtractTaintModel outputModel,
        bool[] removedSources)
    {
        public bool SameName(XlsbName sourceName, XlsbName outputName) =>
            string.Equals(sourceName.Info.Name, outputName.Info.Name, StringComparison.Ordinal) &&
            string.Equals(Scope(source, sourceName), Scope(output, outputName), StringComparison.Ordinal);

        /// <summary>
        /// Compares two records whose formulas sit at the same offsets. Bytes outside name indices
        /// and <paramref name="maskedOffsets"/> (4-byte fields such as BrtName.itab, checked
        /// elsewhere) must be equal.
        /// </summary>
        public void Compare(
            string where,
            Biff12Record expected,
            List<XlsbFormulaSpan> expectedFormulas,
            Biff12Record actual,
            List<XlsbFormulaSpan> actualFormulas,
            int? outputSheet,
            bool isCell,
            int[]? maskedOffsets = null)
        {
            if (expected.Data.Length != actual.Data.Length || expectedFormulas.Count != actualFormulas.Count)
            {
                throw Changed(where, expected.Type);
            }

            byte[] left = (byte[])expected.Data.Clone();
            byte[] right = (byte[])actual.Data.Clone();
            foreach (int offset in maskedOffsets ?? [])
            {
                left.AsSpan(offset, 4).Clear();
                right.AsSpan(offset, 4).Clear();
            }

            for (int index = 0; index < expectedFormulas.Count; index++)
            {
                XlsbFormulaSpan sourceSpan = expectedFormulas[index];
                XlsbFormulaSpan outputSpan = actualFormulas[index];
                if (sourceSpan != outputSpan)
                {
                    throw Changed(where, expected.Type);
                }

                // An empty location formula is an absent one.
                if (sourceSpan.RgceLength == 0 && !isCell)
                {
                    continue;
                }

                XlsbTokens sourceTokens = XlsbTokens.Walk(sourceSpan.Tokens(expected));
                XlsbTokens outputTokens = XlsbTokens.Walk(outputSpan.Tokens(actual));
                if (sourceTokens.IsUnreadable || outputTokens.IsUnreadable ||
                    sourceTokens.Sheets.Count != outputTokens.Sheets.Count ||
                    sourceTokens.Names.Count != outputTokens.Names.Count)
                {
                    throw new ExtractVerificationException($"In {where}, a kept formula cannot be read or changed shape.");
                }

                for (int token = 0; token < sourceTokens.Sheets.Count; token++)
                {
                    CompareSheetToken(where, sourceTokens.Sheets[token], outputTokens.Sheets[token]);
                }

                for (int token = 0; token < sourceTokens.Names.Count; token++)
                {
                    CompareNameToken(where, sourceTokens.Names[token], outputTokens.Names[token]);
                    left.AsSpan(sourceSpan.RgceOffset + sourceTokens.Names[token].Offset, 4).Clear();
                    right.AsSpan(outputSpan.RgceOffset + outputTokens.Names[token].Offset, 4).Clear();
                }

                if (outputTokens.SharedRow is null)
                {
                    FormulaReferences references = output.References(outputTokens);
                    FormulaTaint taint = outputModel.Classify(references, outputSheet);
                    if (taint.Tainted || (isCell && taint.CallsIndirect))
                    {
                        throw new ExtractVerificationException(
                            $"In {where}, a kept formula reads something the output does not have, another workbook, or INDIRECT.");
                    }
                }
            }

            if (!left.AsSpan().SequenceEqual(right))
            {
                throw Changed(where, expected.Type);
            }
        }

        private static string? Scope(XlsbExtractWorkbook workbook, XlsbName name) =>
            name.Info.LocalSheet is int local ? workbook.Sheets[local].Name : null;

        private static ExtractVerificationException Changed(string where, int type) =>
            new($"In {where}, binary record {type} changed.");

        private void CompareSheetToken(string where, XlsbSheetToken expected, XlsbSheetToken actual)
        {
            (XlsbSupportingLinkKind? sourceKind, int sourceFirst, int sourceLast) = source.ResolveXti(expected.Ixti);
            (XlsbSupportingLinkKind? outputKind, int outputFirst, int outputLast) = output.ResolveXti(actual.Ixti);
            if (sourceKind != XlsbSupportingLinkKind.Self || outputKind != XlsbSupportingLinkKind.Self ||
                !source.IsSheetRange(sourceFirst, sourceLast) || !output.IsSheetRange(outputFirst, outputLast) ||
                !string.Equals(source.Sheets[sourceFirst].Name, output.Sheets[outputFirst].Name, StringComparison.Ordinal) ||
                !string.Equals(source.Sheets[sourceLast].Name, output.Sheets[outputLast].Name, StringComparison.Ordinal))
            {
                throw new ExtractVerificationException($"In {where}, a kept formula's sheet reference changed meaning.");
            }

            for (int position = Math.Min(sourceFirst, sourceLast); position <= Math.Max(sourceFirst, sourceLast); position++)
            {
                if (removedSources[position])
                {
                    throw new ExtractVerificationException(
                        $"In {where}, a kept formula's 3-D reference spans removed sheet '{source.Sheets[position].Name}'.");
                }
            }

            if (expected.ListId is { } sourceList)
            {
                if (actual.ListId is not { } outputList ||
                    source.FindTable(sourceList) is not { } sourceTable ||
                    output.FindTable(outputList) is not { } outputTable ||
                    !string.Equals(sourceTable.DisplayName, outputTable.DisplayName, StringComparison.Ordinal))
                {
                    throw new ExtractVerificationException($"In {where}, a kept formula's table reference changed meaning.");
                }
            }
        }

        private void CompareNameToken(string where, XlsbNameToken expected, XlsbNameToken actual)
        {
            XlsbName? sourceName = Name(source, expected);
            XlsbName? outputName = Name(output, actual);
            if (sourceName is null || outputName is null || !SameName(sourceName, outputName))
            {
                throw new ExtractVerificationException($"In {where}, a kept formula's defined name changed meaning.");
            }
        }

        private static XlsbName? Name(XlsbExtractWorkbook workbook, XlsbNameToken token)
        {
            if (token.Ixti is { } ixti &&
                workbook.ResolveXti(ixti) is not (XlsbSupportingLinkKind.Self, XlsbXti.WorkbookLevel, XlsbXti.WorkbookLevel))
            {
                return null;
            }

            return token.NameIndex >= 1 && token.NameIndex <= workbook.Names.Count ? workbook.Names[(int)token.NameIndex - 1] : null;
        }
    }
}
