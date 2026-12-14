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
/// A limited sheet (plans/extract-range.md) is compared with the source's cells placed by
/// <see cref="XlsbKeptRange.PlaceCells"/>: the source records of cells and rows outside the range
/// are passed over and counted, every other cell-table record is compared as above, and a kept row
/// header is unchanged unless its row lost cells, when its column spans are those of the output
/// cells of the row. The output holds no cell outside the
/// range, and its dimension is the extent of the cells left. Around the cells, each merged cell,
/// hyperlink, validation, and conditional format of the output is a source one unchanged and fully
/// inside, each one missing lay wholly outside, list counts match what is left, and every other
/// record is identical. The output's shared and array ranges, data tables, auto filters, sort
/// states, sparklines, and the positions in its tables, pivot tables, comments, drawings, and
/// legacy drawings lie inside. References are judged against the kept ranges, with the relative
/// coordinates of shared formulas, conditional formats, and validations moved over their cells.
/// A data table that reached outside a kept range may not stay beside any other.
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

    /// <param name="sourcePath">The source workbook.</param>
    /// <param name="outputPath">The extracted workbook.</param>
    /// <param name="sheetNames">Every sheet to keep, as requested.</param>
    /// <param name="keptRanges">The kept range of each limited sheet, by requested name.</param>
    /// <param name="keepVbaProject">Whether the VBA project was to be kept.</param>
    /// <param name="changes">The extraction's report.</param>
    /// <param name="cancellationToken">Stops the comparison.</param>
    /// <returns>What the engine compares with the extraction's report.</returns>
    public static SheetExtractionEngine.ExtractVerification Verify(
        string sourcePath,
        string outputPath,
        IReadOnlyList<string> sheetNames,
        IReadOnlyDictionary<string, CellArea> keptRanges,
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

        // The kept range of each limited sheet, by its position in the source and in the output.
        Dictionary<int, CellArea> sourceRanges = [];
        Dictionary<int, CellArea> outputRanges = [];
        foreach ((string name, CellArea range) in keptRanges)
        {
            int index = Array.FindIndex(keptSource, sheet => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (index < 0)
            {
                throw new ExtractVerificationException($"A range is given for sheet '{name}', which the output does not keep.");
            }

            sourceRanges.Add(keptSource[index].Position, range);
            outputRanges.Add(index, range);
        }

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
        // The relationships of hyperlinks wholly outside a kept range go with them.
        List<(Uri Sheet, string Id)> droppedHyperlinks = [];
        foreach ((int position, CellArea range) in sourceRanges)
        {
            PackagePart part = sourceBook.Sheets[position].Part!;
            droppedHyperlinks.AddRange(DroppedHyperlinkRelationships(part, range, cancellationToken).Select(id => (part.Uri, id)));
        }

        removable.UnionWith(droppedHyperlinks);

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
        if (droppedHyperlinks.FirstOrDefault(link => output.GetPart(link.Sheet).RelationshipExists(link.Id)) is { Id: not null } left)
        {
            throw new ExtractVerificationException($"Relationship '{left.Id}' of a hyperlink wholly outside the kept range of '{left.Sheet}' remains.");
        }

        bool removedVbaProject = ExtractVbaProject.Verify(sourceBook.WorkbookPart, output, keepVbaProject);
        CheckLinks(output, outputBook, sourceBook, changes);

        ExtractTaintModel outputModel = outputBook.CreateModel([], userFunctionsRemoved: removedVbaProject, keptRanges: outputRanges);
        FormulaComparer formulas = new(
            sourceBook,
            outputBook,
            outputModel,
            outputBook.CreateModel([], spillAnchorsFrozen: true, keptRanges: outputRanges),
            removed);

        byte[][] sourceStringTable = LoadStrings(sourceStrings, cancellationToken);
        byte[][] outputStringTable = LoadStrings(outputStrings, cancellationToken);
        HashSet<uint> usedOutputStrings = [];
        CellFindings findings = new();
        for (int index = 0; index < keptSource.Length; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            CellArea? range = outputRanges.GetValueOrDefault(index);
            CompareWorksheet(
                keptSource[index],
                outputBook.Sheets[index],
                range,
                outputModel.HasLimitedSheets,
                sourceStringTable,
                outputStringTable,
                usedOutputStrings,
                formulas,
                findings,
                cancellationToken);
            CheckBinaryIndex(keptSource[index], outputBook.Sheets[index]);
            if (range is not null)
            {
                XlsbKeptRange.CheckParts(outputBook.Sheets[index].Part!, range, outputBook.Sheets[index].Name, cancellationToken);
            }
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
            findings.FrozeArrayAnchor,
            keptRanges: sourceRanges));

        // The kept sheets' drawings and VML, re-read from the output alone.
        foreach (FormulaLocation location in OpenXmlFormulaLocations
            .Scan(output, outputBook.Sheets.Select(sheet => (sheet.Position, sheet.Part!)), outputModel, cancellationToken)
            .Locations
            .Where(location => location.Kind == FormulaLocationKind.Content))
        {
            formulas.CheckLocation($"sheet '{outputBook.Sheets[location.Sheet].Name}' {location.Description}", location);
        }

        // Recalculation on load would rebuild a kept data table from a frozen constant, or from
        // cells a data table that reached outside a kept range no longer has.
        if ((findings.FrozenCells > 0 || removedTableFormulas > 0 || findings.DataTableReachedOutside) && findings.KeptDataTable is { } dataTable)
        {
            throw new ExtractVerificationException($"The {dataTable} keeps a data table, but other formulas were frozen.");
        }

        formulas.CheckSpill(findings.FrozeArrayAnchor);
        CheckPivotCaches(sourceBook, outputBook, cancellationToken);
        CheckPivotCacheSources(outputBook, formulas, outputModel, cancellationToken);
        CheckViews(outputBook);
        return new SheetExtractionEngine.ExtractVerification(
            removedVbaProject,
            Array.AsReadOnly([.. keptSource
                .Where(sheet => sourceRanges.ContainsKey(sheet.Position))
                .Select(sheet => new SheetRange(sheet.Name, sourceRanges[sheet.Position]))]),
            findings.RemovedCells);
    }

    // The relationships of hyperlinks wholly outside a limited sheet's range that no kept
    // hyperlink uses. The sheet is streamed: only its hyperlinks are kept.
    private static IEnumerable<string> DroppedHyperlinkRelationships(PackagePart sheet, CellArea range, CancellationToken cancellationToken)
    {
        OpenXmlKeptRange.HyperlinkRelationships hyperlinks = new();
        foreach (Biff12Record record in XlsbPackage.ReadRecords(sheet, cancellationToken).Where(record => record.Type == XlsbExtractRecords.HLink))
        {
            if (XlsbExtractRecords.Hyperlink(record).RelationshipId is { Length: > 0 } id)
            {
                (range.Intersects(XlsbExtractRecords.Rectangle(record, 0)) ? hyperlinks.Kept : hyperlinks.Dropped).Add(id);
            }
        }

        return hyperlinks.ToDelete;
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
                    maskedOffsets: [5],
                    definedName: true);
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
    // the first kept data table, and on a limited sheet the cells outside its range. The records
    // around a limited sheet's cells are collected and compared as units after the cells.
    private static void CompareWorksheet(
        XlsbSheet sourceSheet,
        XlsbSheet outputSheet,
        CellArea? range,
        bool placed,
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
        IEnumerable<Biff12Record> sourceAll = Records(new Biff12Reader(new BufferedStream(sourceStream)), cancellationToken);
        IEnumerable<Biff12Record> outputAll = Records(new Biff12Reader(new BufferedStream(outputStream)), cancellationToken);
        (List<Biff12Record> Before, List<Biff12Record> After) sourceAround = ([], []);
        (List<Biff12Record> Before, List<Biff12Record> After) outputAround = ([], []);
        IEnumerable<(Biff12Record Record, bool Outside)> sourceRecords = range is null
            ? sourceAll.Select(record => (record, false))
            : Cells(XlsbKeptRange.PlaceCells(sourceAll, range, sourceSheet.Name), sourceAround);
        using IEnumerator<Biff12Record> outputRecords = (range is null
            ? outputAll
            : Cells(outputAll.Select(record => (record, false)), outputAround).Select(placed => placed.Record)).GetEnumerator();
        bool hasOutput = outputRecords.MoveNext();
        Biff12Record actual = hasOutput ? outputRecords.Current : default;

        SharedFormulaStructure structure = new(where);
        bool droppedCellMeta = false;
        IReadOnlyList<CellArea>? conditionalFormat = null;
        (uint Row, uint Column)? previousCell = null;
        uint sourceRow = 0;
        uint outputRow = 0;
        CellArea? outputExtent = null;

        // A kept row of a limited sheet: its source and output headers, whether the source row
        // lost a cell, and the columns of the output cells read so far.
        (Biff12Record Source, Biff12Record Output)? keptRow = null;
        bool rowLostCell = false;
        List<uint> rowColumns = [];
        foreach ((Biff12Record expected, bool outside) in sourceRecords)
        {
            (uint Row, uint Column)? formulaCell = previousCell;
            previousCell = null;
            if (range is not null && expected.Type is XlsbExtractRecords.RowHeader or XlsbExtractRecords.EndSheetData)
            {
                FinishRow();
            }

            if (expected.Type == XlsbExtractRecords.RowHeader)
            {
                sourceRow = expected.ReadUInt32(0);
            }

            if (range is not null && expected.Type == XlsbExtractRecords.DataTable && !XlsbKeptRange.DataTableInside(expected, range))
            {
                findings.DataTableReachedOutside = true;
            }

            // The source records outside a limited sheet's range, which the output must not have.
            // A deleted array formula whose range reaches inside counts as frozen.
            if (outside)
            {
                rowLostCell |= XlsbExtractRecords.IsCell(expected.Type);
                findings.RemovedCells += XlsbExtractRecords.IsCell(expected.Type) ? 1 : 0;
                findings.FrozeArrayAnchor |= expected.Type == XlsbExtractRecords.ArrayFormula &&
                    range!.Intersects(XlsbExtractRecords.Rectangle(expected, 0));
                continue;
            }

            if (placed)
            {
                conditionalFormat = XlsbKeptRange.ConditionalFormatAreas(expected) ??
                    (expected.Type is XlsbExtractRecords.EndConditionalFormatting or XlsbExtractRecords.EndConditionalFormatting14 ? null : conditionalFormat);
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
                uint column = expected.ReadUInt32(0);
                formulas.Compare(
                    where,
                    expected,
                    [XlsbExtractRecords.CellFormula(expected)],
                    actual,
                    [span],
                    outputSheet.Position,
                    isCell: true,
                    origin: new XlsbFormulaOrigin((int)sourceRow + 1, (int)column + 1));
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
                        {
                            // A shared formula is written for its anchor and applies over its range.
                            CellArea? box = placed ? XlsbExtractRecords.Rectangle(actual, 0) : null;
                            if (range is not null && !range.Contains(box!))
                            {
                                throw new ExtractVerificationException(
                                    $"In {where}, a kept shared or array formula covers cells outside the kept range {range}.");
                            }

                            bool shared = expected.Type == XlsbExtractRecords.SharedFormula;
                            (uint anchorRow, uint anchorColumn) = formulaCell ?? (0, 0);
                            XlsbFormulaOrigin origin = new((int)anchorRow + 1, (int)anchorColumn + 1, Offsets: shared, Shared: shared);
                            formulas.Compare(
                                where,
                                expected,
                                [XlsbExtractRecords.RangeFormula(expected)],
                                actual,
                                [XlsbExtractRecords.RangeFormula(actual)],
                                outputSheet.Position,
                                isCell: true,
                                origin,
                                shared && box is not null ? ReferenceShift.Over(box, origin.Row, origin.Column) : ReferenceShift.None);
                            break;
                        }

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
                        CompareLocation(where, expected, actual, conditionalFormat, outputSheet.Position, formulas, placed);
                        break;

                    case XlsbSheetRecordRole.FormulaFree when range is not null && expected.Type == XlsbExtractRecords.RowHeader:
                        // Its spans are checked against its cells once they are read.
                        keptRow = (expected, actual);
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

            if (XlsbFormulaCells.IsFormula(expected.Type))
            {
                previousCell = (sourceRow, expected.ReadUInt32(0));
            }

            // Cell metadata goes only with the cell it precedes, past any value metadata, when that
            // cell is a frozen formula.
            if (droppedCellMeta && expected.Type == XlsbExtractRecords.ValueMeta)
            {
                Consume(actual);
                continue;
            }

            if (droppedCellMeta && !frozenCell)
            {
                throw new ExtractVerificationException($"In {where}, cell metadata was dropped before a cell that was not frozen.");
            }

            droppedCellMeta = false;
            Consume(actual);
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
        if (range is not null)
        {
            // Each side of the cell table is compared on its own: the grammar places a record on
            // one side only, such as BrtWsDim before the cells.
            LimitedSheet limited = new(range, outputExtent, outputSheet.Position, formulas);
            CompareUnits(where, XlsbKeptRange.Parse(sourceAround.Before, sourceSheet.Name), ParseOutput(outputAround.Before), limited);
            CompareUnits(where, XlsbKeptRange.Parse(sourceAround.After, sourceSheet.Name), ParseOutput(outputAround.After), limited);
        }

        List<XlsbUnit> ParseOutput(List<Biff12Record> records)
        {
            try
            {
                return XlsbKeptRange.Parse(records, outputSheet.Name);
            }
            catch (Exception exception) when (exception is InvalidDataException or ExtractFailureException)
            {
                throw new ExtractVerificationException($"In {where}, the records around the cells cannot be read: {exception.Message}");
            }
        }

        // Reads the output record just compared, places it, and moves to the next.
        void Consume(Biff12Record record)
        {
            structure.Read(record);
            if (range is not null && record.Type == XlsbExtractRecords.RowHeader)
            {
                outputRow = record.ReadUInt32(0);
            }
            else if (range is not null && XlsbExtractRecords.IsCell(record.Type))
            {
                CellArea cell = CellArea.Cell((int)outputRow + 1, (int)record.ReadUInt32(0) + 1);
                if (!range.Contains(cell))
                {
                    throw new ExtractVerificationException($"In {where}, the output keeps cell {cell}, outside the kept range {range}.");
                }

                outputExtent = outputExtent?.Union(cell) ?? cell;
                rowColumns.Add(record.ReadUInt32(0));
            }

            hasOutput = outputRecords.MoveNext();
            actual = hasOutput ? outputRecords.Current : default;
        }

        // A kept row keeps its header but for its column spans. A row that lost a cell has the
        // spans of the output cells, each starting and ending at a cell (BrtColSpan, 2.5.9);
        // one that lost none is unchanged.
        void FinishRow()
        {
            if (keptRow is { } kept)
            {
                const int SpansOffset = 13;
                bool same = kept.Output.Data.Length >= SpansOffset && kept.Source.Data.Length >= SpansOffset &&
                    kept.Source.Data.AsSpan(0, SpansOffset).SequenceEqual(kept.Output.Data.AsSpan(0, SpansOffset)) &&
                    (rowLostCell
                        ? XlsbKeptRange.Spans(kept.Output).SequenceEqual(XlsbKeptRange.SpansOf(rowColumns))
                        : kept.Source.Data.AsSpan().SequenceEqual(kept.Output.Data));
                if (!same)
                {
                    throw new ExtractVerificationException(
                        $"In {where}, a kept row header changed, or its column spans are not those of the cells left in row {kept.Source.ReadUInt32(0) + 1}.");
                }
            }

            keptRow = null;
            rowLostCell = false;
            rowColumns.Clear();
        }
    }

    private static IEnumerable<Biff12Record> Records(Biff12Reader reader, CancellationToken cancellationToken)
    {
        long count = 0;
        while (reader.TryRead(out Biff12Record record))
        {
            if (++count % 4096 == 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
            }

            yield return record;
        }
    }

    // The cell table of a sheet's records, BrtBeginSheetData to BrtEndSheetData; every other
    // record goes to around, before or after the first cell table.
    private static IEnumerable<(Biff12Record Record, bool Outside)> Cells(
        IEnumerable<(Biff12Record Record, bool Outside)> records,
        (List<Biff12Record> Before, List<Biff12Record> After) around)
    {
        bool inCells = false;
        bool seenCells = false;
        foreach ((Biff12Record record, bool outside) in records)
        {
            inCells |= record.Type == XlsbExtractRecords.BeginSheetData;
            if (inCells)
            {
                seenCells = true;
                yield return (record, outside);
                inCells = record.Type != XlsbExtractRecords.EndSheetData;
            }
            else
            {
                (seenCells ? around.After : around.Before).Add(record);
            }
        }
    }

    // A formula location: its formulas are relative to the cells of its conditional format or
    // validation, which matter only while a sheet is limited.
    private static void CompareLocation(
        string where,
        Biff12Record expected,
        Biff12Record actual,
        IReadOnlyList<CellArea>? conditionalFormat,
        int outputSheet,
        FormulaComparer formulas,
        bool placed)
    {
        IReadOnlyList<CellArea>? areas = placed ? XlsbKeptRange.LocationAreas(expected, conditionalFormat) : null;
        formulas.Compare(
            where,
            expected,
            XlsbExtractRecords.LocationFormulas(expected),
            actual,
            XlsbExtractRecords.LocationFormulas(actual),
            outputSheet,
            isCell: false,
            areas is null ? null : new XlsbFormulaOrigin(areas[0].FirstRow, areas[0].FirstColumn, Offsets: true),
            areas is null ? ReferenceShift.None : ReferenceShift.OverList(areas));
    }

    // The records around a limited sheet's cells: every source unit not wholly outside the range
    // is in the output, unchanged but for the dimension and list counts, and fully inside where it
    // has a position; no other unit is.
    private static void CompareUnits(string where, IReadOnlyList<XlsbUnit> source, IReadOnlyList<XlsbUnit> output, LimitedSheet sheet)
    {
        int next = 0;
        foreach (XlsbUnit expected in source)
        {
            if (WhollyOutside(expected, sheet.Range))
            {
                continue;
            }

            if (next >= output.Count || output[next].Kind != expected.Kind || output[next].Key.Type != expected.Key.Type)
            {
                throw new ExtractVerificationException($"In {where}, binary record {expected.Key.Type} is missing or out of order.");
            }

            XlsbUnit actual = output[next++];
            switch (expected.Kind)
            {
                case XlsbRangeContent.Dimension:
                    {
                        // BrtWsDim: rwFirst, rwLast, colFirst, colLast, zero-based; A1 for no cells.
                        CellArea extent = sheet.Extent ?? CellArea.Cell(1, 1);
                        Biff12Record dimension = actual.Records[0];
                        dimension.RequireLength(16);
                        if (dimension.Data.Length != expected.Records[0].Data.Length ||
                            !dimension.Data.AsSpan(16).SequenceEqual(expected.Records[0].Data.AsSpan(16)) ||
                            dimension.ReadUInt32(0) != extent.FirstRow - 1 || dimension.ReadUInt32(4) != extent.LastRow - 1 ||
                            dimension.ReadUInt32(8) != extent.FirstColumn - 1 || dimension.ReadUInt32(12) != extent.LastColumn - 1)
                        {
                            throw new ExtractVerificationException($"In {where}, the dimension is not the extent of the cells left.");
                        }

                        break;
                    }

                case XlsbRangeContent.Container:
                    CompareListBegin(where, expected.Records[0], actual.Records[0], actual.Children);
                    CompareRecord(where, expected.Records[1], actual.Records[1], null, sheet);
                    CompareUnits(where, expected.Children, actual.Children, sheet);
                    break;

                default:
                    if (expected.Records.Count != actual.Records.Count)
                    {
                        throw new ExtractVerificationException($"In {where}, binary record group {expected.Records[0].Type} changed.");
                    }

                    IReadOnlyList<CellArea>? conditionalFormat = XlsbKeptRange.ConditionalFormatAreas(expected.Key);
                    for (int index = 0; index < expected.Records.Count; index++)
                    {
                        CompareRecord(where, expected.Records[index], actual.Records[index], conditionalFormat, sheet);
                    }

                    if (expected.Kind is XlsbRangeContent.Item or XlsbRangeContent.WholeByPosition)
                    {
                        Inside(where, XlsbKeptRange.Describe(actual.Key.Type), XlsbKeptRange.Areas(actual), sheet.Range);
                    }
                    else if (expected.Kind == XlsbRangeContent.RequiredInside)
                    {
                        foreach ((string what, CellArea area) in XlsbKeptRange.RequiredAreas(actual))
                        {
                            Inside(where, what, [area], sheet.Range);
                        }
                    }

                    break;
            }
        }

        if (next != output.Count)
        {
            throw new ExtractVerificationException($"In {where}, the output has records the source does not.");
        }

        static void Inside(string where, string what, IEnumerable<CellArea> areas, CellArea range)
        {
            if (areas.Any(area => !range.Contains(area)))
            {
                throw new ExtractVerificationException($"In {where}, a kept {what} is not fully inside the kept range {range}.");
            }
        }
    }

    // A unit the transform drops: a merged cell, hyperlink, validation, or conditional format
    // wholly outside the range, or a list whose every item is.
    private static bool WhollyOutside(XlsbUnit unit, CellArea range) =>
        unit.Kind switch
        {
            XlsbRangeContent.Item or XlsbRangeContent.WholeByPosition => OpenXmlKeptRange.IsWhollyOutside(XlsbKeptRange.Areas(unit), range),
            XlsbRangeContent.Container => unit.Children.Count > 0 && unit.Children.All(child => WhollyOutside(child, range)),
            _ => false,
        };

    private static void CompareRecord(string where, Biff12Record expected, Biff12Record actual, IReadOnlyList<CellArea>? conditionalFormat, LimitedSheet sheet)
    {
        if (expected.Type != actual.Type)
        {
            throw new ExtractVerificationException($"In {where}, binary record {expected.Type} is missing or out of order.");
        }

        if (XlsbExtractRecords.SheetRole(expected.Type) == XlsbSheetRecordRole.Location)
        {
            CompareLocation(where, expected, actual, conditionalFormat, sheet.OutputPosition, sheet.Formulas, placed: true);
        }
        else if (!expected.Data.AsSpan().SequenceEqual(actual.Data))
        {
            throw new ExtractVerificationException($"In {where}, binary record {expected.Type} changed.");
        }
    }

    // A list's begin record, unchanged but for its count of items, which must be the items left.
    // BrtBeginMergeCells: cmcs at 0; BrtBeginDVals: idvMac at 14; BrtBeginDVals14: idvMac at 18.
    private static void CompareListBegin(string where, Biff12Record expected, Biff12Record actual, IReadOnlyList<XlsbUnit> children)
    {
        int? offset = expected.Type switch
        {
            XlsbExtractRecords.BeginMergeCells => 0,
            XlsbExtractRecords.BeginDataValidations => 14,
            XlsbExtractRecords.BeginDataValidations14 => 18,
            _ => null,
        };
        if (offset is not int at)
        {
            if (expected.Type != actual.Type || !expected.Data.AsSpan().SequenceEqual(actual.Data))
            {
                throw new ExtractVerificationException($"In {where}, binary record {expected.Type} changed.");
            }

            return;
        }

        expected.RequireLength(at + 4);
        actual.RequireLength(at + 4);
        byte[] left = (byte[])expected.Data.Clone();
        byte[] right = (byte[])actual.Data.Clone();
        left.AsSpan(at, 4).Clear();
        right.AsSpan(at, 4).Clear();
        if (!left.AsSpan().SequenceEqual(right) || actual.ReadUInt32(at) != children.Count(child => child.Kind == XlsbRangeContent.Item))
        {
            throw new ExtractVerificationException($"In {where}, list record {expected.Type} changed or does not count the items left.");
        }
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
                formulas.Compare(
                    where,
                    record,
                    [XlsbExtractRecords.TableColumnFormula(record)],
                    actual[next],
                    [XlsbExtractRecords.TableColumnFormula(actual[next])],
                    output.Sheet,
                    isCell: true,
                    relativeUnknown: true);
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

    // Each kept pivot table's cache source, re-read from the output alone like any other location.
    private static void CheckPivotCacheSources(XlsbExtractWorkbook output, FormulaComparer formulas, ExtractTaintModel outputModel, CancellationToken cancellationToken)
    {
        foreach (XlsbSheet sheet in output.Sheets)
        {
            foreach (PackagePart pivotTable in XlsbPackage.GetRelatedParts(sheet.Part!, XlsbExtractWorkbook.PivotTableRelationship))
            {
                PackagePart cache = XlsbPackage.GetRelatedParts(pivotTable, XlsbExtractWorkbook.PivotCacheDefinitionRelationship).SingleOrDefault() ??
                    throw new ExtractVerificationException($"A pivot table on sheet '{sheet.Name}' has no pivot cache.");
                (string text, FormulaReferences references) = XlsbPivotTables.CacheSource(cache, outputModel, cancellationToken);
                formulas.CheckLocation(
                    $"sheet '{sheet.Name}' pivot table",
                    new FormulaLocation(FormulaLocationKind.Content, "pivot table", sheet.Position, text, references));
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

        /// <summary>Gets or sets the source cells of limited sheets that lay outside their range.</summary>
        public int RemovedCells { get; set; }

        /// <summary>Gets or sets a value indicating whether a source data table reached outside a kept range.</summary>
        public bool DataTableReachedOutside { get; set; }
    }

    /// <summary>A limited output sheet, for comparing the records around its cells.</summary>
    /// <param name="Range">Its kept range.</param>
    /// <param name="Extent">The extent of its cells; null when none is left.</param>
    /// <param name="OutputPosition">Its position in the output.</param>
    /// <param name="Formulas">The formula comparer.</param>
    private sealed record LimitedSheet(CellArea Range, CellArea? Extent, int OutputPosition, FormulaComparer Formulas);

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
            if (outputModel.Classify(location.References, location.Sheet, location.Shift).Tainted)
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

            if (spillModel.Classify(location.References, location.Sheet, location.Shift).Tainted)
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
            XlsbFormulaOrigin? origin = null,
            ReferenceShift? shift = null,
            int[]? maskedOffsets = null,
            bool relativeUnknown = false,
            bool definedName = false)
        {
            // Without a shift relative coordinates are judged where they are written, as before
            // ranges; relativeUnknown marks a formula with no cell of its own. A defined name's
            // definition is judged as the model judges names: its bare references mean any sheet.
            shift = relativeUnknown ? null : shift ?? ReferenceShift.None;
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

                XlsbTokens sourceTokens = XlsbTokens.Walk(sourceSpan.Tokens(expected), origin);
                XlsbTokens outputTokens = XlsbTokens.Walk(outputSpan.Tokens(actual), origin);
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
                    FormulaTaint taint = Classify(outputModel, references);
                    if (taint.Tainted || (isCell && (taint.CallsIndirect || taint.CallsUserFunction)))
                    {
                        throw new ExtractVerificationException(
                            $"In {where}, a kept formula reads something the output does not have, another workbook, or INDIRECT, " +
                            "or calls a function of the removed VBA project.");
                    }

                    // Directly or through a defined name.
                    if (Classify(spillModel, references).Tainted)
                    {
                        spillUser ??= where;
                    }
                }
            }

            if (!left.AsSpan().SequenceEqual(right))
            {
                throw Changed(where, expected.Type);
            }

            FormulaTaint Classify(ExtractTaintModel model, FormulaReferences references) =>
                definedName ? model.ClassifyDefinedName(references, outputSheet) : model.Classify(references, outputSheet, shift);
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
