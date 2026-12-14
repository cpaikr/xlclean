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
/// byte-identical. From the source side, every relationship and part survives unless
/// <see cref="ExtractPackageComparison"/> lists it as removable or it is the binary index of a
/// changed sheet. The VBA project is gone by default and byte-identical when it was to be kept.
/// Defined names are the source names minus the deleted ones, in order, and only
/// names local to a removed sheet or tainted are deleted. No link to another workbook remains,
/// every Xti is valid, and every kept pivot table's cache id resolves to the cache part the
/// source listed for it.
/// </para>
/// <para>
/// Cells: each kept worksheet is streamed beside its source. Every record is identical, or is a
/// formula cell that became exactly its saved value, or is a range definition, data table, or
/// cell-metadata record that was dropped with the cells that used it, or is a shared-string cell
/// whose string has the same content, or holds formulas that mean the same thing. Cell metadata
/// may go only with the frozen formula it precedes. The output's shared and array formulas are
/// then re-read on their own: each range record follows a kept formula cell in its range, and
/// each PtgExp cell names such a cell and lies in its range. Dropped table formula definitions
/// match the reported count, and no web-publish item remains. When a cell lost its formula or a
/// table its formula definition, no data table remains, and when an array formula was dropped,
/// no kept formula, name, or location uses the spill operator. The kept sheets' XML parts
/// (drawings, VML) are scanned as in .xlsx.
/// </para>
/// <para>
/// "The same thing" is checked token by token: every byte is equal except name indices; every
/// sheet token names the same sheets by name in both workbooks, and its source span covers no
/// removed sheet by source position, so a span that lost a middle sheet fails; every name token
/// names the same name and scope. Each kept formula is then re-read from the output alone: it must
/// resolve fully, read no other workbook, and as a cell formula call no INDIRECT and, when the
/// VBA project was removed, no function Excel does not define.
/// </para>
/// </remarks>
internal static class XlsbExtractVerifier
{
    private const string ExternalLinkContentType = "application/vnd.ms-excel.externalLink";

    /// <returns>Whether the source had a VBA project that the output no longer has.</returns>
    public static bool Verify(
        string sourcePath,
        string outputPath,
        IReadOnlyList<string> sheetNames,
        bool keepVbaProject,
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

        if (ExtractPackageComparison.ExtendedPropertiesUri(source) is { } properties)
        {
            rewritten.Add(properties);
        }

        HashSet<(Uri Source, string Id)> removable = ExtractPackageComparison.RemovableRelationships(
            source,
            sourceBook.WorkbookPart,
            sourceBook.Sheets.Where(sheet => removed[sheet.Position]).Select(sheet => sheet.RelationshipId),
            keptSource.Select(sheet => sheet.Part!),
            cache => XlsbPivotTables.HasWorkbookSource(cache, cancellationToken),
            keepVbaProject);
        foreach (XlsbSheet sheet in keptSource)
        {
            // A binary index holds offsets into its sheet stream, so it goes when the stream changed.
            if (!ExtractPackageComparison.SameBytes(sheet.Part!, output.GetPart(sheet.Part!.Uri)))
            {
                foreach (PackageRelationship index in sheet.Part!.GetRelationshipsByType(XlsbSheetExtractor.BinaryIndexRelationship))
                {
                    removable.Add((sheet.Part.Uri, index.Id));
                }
            }
        }

        ExtractPackageComparison.Compare(source, output, rewritten, removable);
        bool removedVbaProject = ExtractVbaProject.Verify(sourceBook.WorkbookPart, output, keepVbaProject);
        CheckLinks(output, outputBook, sourceBook, changes);

        ExtractTaintModel outputModel = outputBook.CreateModel([], userFunctionsRemoved: removedVbaProject);
        FormulaComparer formulas = new(sourceBook, outputBook, outputModel, outputBook.CreateModel([], spillAnchorsFrozen: true), removed);

        byte[][] sourceStringTable = LoadStrings(sourceStrings, cancellationToken);
        byte[][] outputStringTable = LoadStrings(outputStrings, cancellationToken);
        HashSet<uint> usedOutputStrings = [];
        CellFindings findings = new();
        for (int index = 0; index < keptSource.Length; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            CompareWorksheet(
                keptSource[index],
                outputBook.Sheets[index],
                sourceStringTable,
                outputStringTable,
                usedOutputStrings,
                formulas,
                findings,
                cancellationToken);
            CheckBinaryIndex(keptSource[index], outputBook.Sheets[index]);
        }

        int frozen = findings.FrozenCells + findings.DroppedDataTables;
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

        CompareNames(sourceBook, outputBook, formulas, changes, sourceBook.CreateModel(
            sourceBook.Sheets.Where(sheet => removed[sheet.Position]).Select(sheet => sheet.Position),
            findings.FrozeArrayAnchor));

        // The kept sheets' drawings and VML, re-read from the output alone.
        foreach (FormulaLocation location in OpenXmlFormulaLocations
            .Scan(output, outputBook.Sheets.Select(sheet => (sheet.Position, sheet.Part!)), outputModel, cancellationToken)
            .Locations
            .Where(location => location.Kind == FormulaLocationKind.Content))
        {
            formulas.CheckLocation($"sheet '{outputBook.Sheets[location.Sheet].Name}' {location.Description}", location);
        }

        // Recalculation on load would rebuild a kept data table from a frozen constant.
        if ((findings.FrozenCells > 0 || removedTableFormulas > 0) && findings.KeptDataTable is { } dataTable)
        {
            throw new ExtractVerificationException($"The {dataTable} keeps a data table, but other formulas were frozen.");
        }

        formulas.CheckSpill(findings.FrozeArrayAnchor);
        CheckPivotCaches(sourceBook, outputBook, cancellationToken);
        CheckViews(outputBook);
        return removedVbaProject;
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

    // The output names are the source names in order, less only names local to a removed sheet
    // or tainted under the source model for this extraction.
    private static void CompareNames(
        XlsbExtractWorkbook source,
        XlsbExtractWorkbook output,
        FormulaComparer formulas,
        SheetExtractionChanges changes,
        ExtractTaintModel sourceModel)
    {
        int next = 0;
        int removed = 0;
        for (int index = 0; index < source.Names.Count; index++)
        {
            XlsbName name = source.Names[index];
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
            else if (!sourceModel.IsNameTainted(index))
            {
                throw new ExtractVerificationException(
                    $"Defined name '{name.Info.Name}' was removed, but it reads only what the output keeps.");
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

        if (!ExtractPackageComparison.SameBytes(sourceSheet.Part!, outputSheet.Part))
        {
            throw new ExtractVerificationException($"Sheet '{sourceSheet.Name}' changed but kept its binary index.");
        }
    }

    // Adds to findings the cells that became values, the dropped data tables and array formulas,
    // and the first kept data table.
    private static void CompareWorksheet(
        XlsbSheet sourceSheet,
        XlsbSheet outputSheet,
        byte[][] sourceStrings,
        byte[][] outputStrings,
        HashSet<uint> usedOutputStrings,
        FormulaComparer formulas,
        CellFindings findings,
        CancellationToken cancellationToken)
    {
        string where = $"sheet '{sourceSheet.Name}'";
        using Stream sourceStream = sourceSheet.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using Stream outputStream = outputSheet.Part!.GetStream(FileMode.Open, FileAccess.Read);
        Biff12Reader sourceReader = new(new BufferedStream(sourceStream));
        Biff12Reader outputReader = new(new BufferedStream(outputStream));
        bool hasOutput = outputReader.TryRead(out Biff12Record actual);

        SharedFormulaStructure structure = new(where);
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
                    case XlsbExtractRecords.SharedFormula when !droppedCellMeta:
                        continue;
                    case XlsbExtractRecords.ArrayFormula when !droppedCellMeta:
                        findings.FrozeArrayAnchor = true;
                        continue;
                    case XlsbExtractRecords.DataTable when !droppedCellMeta:
                        findings.DroppedDataTables++;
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

                findings.FrozenCells++;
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

                        if (expected.Type == XlsbExtractRecords.DataTable)
                        {
                            findings.KeptDataTable ??= where;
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

    // Every kept pivot table's cache id resolves in the output's cache list, to the cache part the
    // source's list named for that id.
    private static void CheckPivotCaches(XlsbExtractWorkbook source, XlsbExtractWorkbook output, CancellationToken cancellationToken)
    {
        Dictionary<uint, Uri?> sourceCaches = ListedPivotCaches(source);
        Dictionary<uint, Uri?> outputCaches = ListedPivotCaches(output);
        foreach (XlsbSheet sheet in output.Sheets)
        {
            foreach (PackagePart pivotTable in XlsbPackage.GetRelatedParts(sheet.Part!, XlsbExtractWorkbook.PivotTableRelationship))
            {
                uint cache = XlsbPivotTables.CacheId(pivotTable, cancellationToken);
                if (!outputCaches.TryGetValue(cache, out Uri? listed) || listed is null)
                {
                    throw new ExtractVerificationException($"A pivot table on sheet '{sheet.Name}' uses pivot cache {cache}, which the output does not have.");
                }

                if (!sourceCaches.TryGetValue(cache, out Uri? before) || before != listed)
                {
                    throw new ExtractVerificationException(
                        $"A pivot table on sheet '{sheet.Name}' uses pivot cache {cache}, which now names another cache than in the source.");
                }
            }
        }
    }

    private static Dictionary<uint, Uri?> ListedPivotCaches(XlsbExtractWorkbook workbook)
    {
        Dictionary<uint, Uri?> caches = [];
        foreach (Biff12Record record in workbook.Records.Where(record => record.Type == XlsbExtractRecords.BeginPivotCacheId))
        {
            // BrtBeginPivotCacheID (2.4.169): idSx (4), RelID.
            caches[record.ReadUInt32(0)] = record.ReadWideString(4, out _) is { } relationshipId &&
                workbook.WorkbookPart.RelationshipExists(relationshipId)
                    ? XlsbPackage.GetRelatedPart(workbook.WorkbookPart, relationshipId, XlsbExtractWorkbook.PivotCacheDefinitionRelationship)?.Uri
                    : null;
        }

        return caches;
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

                // A cell that owns a range is that range's anchor; pointing elsewhere makes two
                // owners of one formula.
                if (anchor != (memberRow, memberColumn) && ranges.ContainsKey((memberRow, memberColumn)))
                {
                    throw new ExtractVerificationException(
                        $"In {where}, a cell that owns a shared or array formula shares another cell's formula.");
                }
            }
        }
    }

    /// <summary>What the cell comparison found across the kept worksheets.</summary>
    private sealed class CellFindings
    {
        /// <summary>Gets or sets the formula cells that became their saved values.</summary>
        public int FrozenCells { get; set; }

        /// <summary>Gets or sets the data-table records dropped.</summary>
        public int DroppedDataTables { get; set; }

        /// <summary>Gets or sets a value indicating whether an array formula record was dropped.</summary>
        public bool FrozeArrayAnchor { get; set; }

        /// <summary>Gets or sets where the first kept data table is, if any.</summary>
        public string? KeptDataTable { get; set; }
    }

    /// <summary>Checks that kept formulas mean in the output what they meant in the source.</summary>
    /// <param name="spillModel">The output model with every use of the spill operator tainted.</param>
    private sealed class FormulaComparer(
        XlsbExtractWorkbook source,
        XlsbExtractWorkbook output,
        ExtractTaintModel outputModel,
        ExtractTaintModel spillModel,
        bool[] removedSources)
    {
        private readonly ExtractTaintModel sourceOrder = source.CreateModel([]);
        private string? spillUser;

        /// <summary>Fails when a frozen array anchor leaves a spill reference behind.</summary>
        public void CheckSpill(bool frozeArrayAnchor)
        {
            if (frozeArrayAnchor && spillUser is not null)
            {
                throw new ExtractVerificationException(
                    $"In {spillUser}, a kept formula uses the spill operator, but an array formula was frozen and no longer spills.");
            }
        }

        /// <summary>Checks a location of the output's XML parts against the output alone.</summary>
        public void CheckLocation(string where, FormulaLocation location)
        {
            if (outputModel.Classify(location.References, location.Sheet).Tainted)
            {
                throw new ExtractVerificationException(
                    $"The {where} reads something the output does not have or another workbook: '{location.Text}'.");
            }

            // The output's own order cannot show a removed middle sheet; the source's can.
            if (sourceOrder.SpansSheetMissingFrom(location.References, outputModel))
            {
                throw new ExtractVerificationException(
                    $"The {where} spans sheets of the source that the output does not have: '{location.Text}'.");
            }

            if (spillModel.Classify(location.References, location.Sheet).Tainted)
            {
                spillUser ??= $"the {where}";
            }
        }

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
                    if (taint.Tainted || (isCell && (taint.CallsIndirect || taint.CallsUserFunction)))
                    {
                        throw new ExtractVerificationException(
                            $"In {where}, a kept formula reads something the output does not have, another workbook, or INDIRECT, " +
                            "or calls a function of the removed VBA project.");
                    }

                    // Directly or through a defined name.
                    if (spillModel.Classify(references, outputSheet).Tainted)
                    {
                        spillUser ??= where;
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
