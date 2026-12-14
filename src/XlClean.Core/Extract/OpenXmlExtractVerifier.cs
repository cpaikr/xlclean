namespace XlClean.Core.Extract;

using System.Globalization;
using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;
using XlClean.Core.Styles;

/// <summary>
/// Proves that an extracted .xlsx or .xlsm package holds exactly the kept sheets of its source,
/// unchanged apart from frozen formulas, and that nothing it keeps reads what was removed.
/// </summary>
/// <remarks>
/// <para>
/// Workbook: the output's sheets are the requested ones, in source order, with their source
/// entries; no part of a removed sheet remains; no part was added; every part outside the
/// workbook part, the kept worksheets and their tables, the shared-string table, and the
/// extended properties is byte-identical, with the same relationships. From the source side,
/// every relationship and part survives unless <see cref="ExtractPackageComparison"/> lists it as
/// removable, and every source defined name survives unless it is local to a removed sheet or
/// tainted. The VBA project is gone by default and byte-identical when it was to be kept
/// (<see cref="ExtractVbaProject.Verify"/>). Every kept pivot table's cache id is in the
/// workbook's cache list, pointing at the cache the table uses and the source listed for that id.
/// </para>
/// <para>
/// Cells: each kept worksheet is streamed beside its source. Every cell is identical, or was a
/// formula and is now the same cell without it, holding a saved value. Shared strings are
/// compared by content, not index, and the output's table holds no string a kept cell does not
/// use. Everything else in the worksheet is identical. Kept tables are identical apart from
/// removed formula definitions. When a cell lost its formula or a table its formula definition,
/// no data table remains, and when an array formula lost its definition, no kept formula,
/// name, or location uses the spill operator.
/// </para>
/// <para>
/// References: the output is re-read on its own. Every formula-bearing location reads only sheets
/// the output has and no other workbook, every 3-D span covers only kept sheets in the source
/// order, every name it uses is a source name with the same text, no identifier names a table
/// that was removed, and no kept cell formula calls INDIRECT, or, when the VBA project was removed,
/// a function Excel does not define.
/// </para>
/// <para>
/// A limited sheet (plans/extract-range.md) is compared differently. Every source cell inside its
/// kept range is in the output, identical or frozen; the output holds no cell and no row outside
/// it; a kept row may only lose a <c>spans</c> hint; and the dimension is the extent of the cells
/// left. Each merged cell, hyperlink, conditional format, validation, and cell watch of the output
/// is a source item unchanged and fully inside, and each source item missing from the output lay
/// wholly outside; every other child is identical. The output's shared, array, and data-table
/// ranges, auto filters, sort states, scenarios, sparklines, control anchors, and the positions
/// in its tables, pivot tables, drawings, legacy drawings, and comments lie inside. References are
/// judged against the kept ranges, shared formulas by the hull of their shifted references. The
/// relationships of hyperlinks wholly outside must go. The source cells missing from the output
/// are counted for the engine to compare with the report.
/// </para>
/// <para>
/// The reference check shares <see cref="OpenXmlFormulaScanner"/> with the transform, and the
/// position readers of <see cref="OpenXmlKeptRange"/>, so a defect in them can pass it. The cell
/// comparison and the Excel round trip are the independent checks.
/// </para>
/// </remarks>
internal static class OpenXmlExtractVerifier
{
    private const string ExternalLinkContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

    private static readonly XNamespace Main = OpenXmlExtractWorkbook.Main;

    /// <param name="sourcePath">The source workbook.</param>
    /// <param name="outputPath">The extracted workbook.</param>
    /// <param name="sheetNames">Every sheet to keep, as requested.</param>
    /// <param name="keptRanges">The kept range of each limited sheet, by requested name.</param>
    /// <param name="keepVbaProject">Whether the VBA project was to be kept.</param>
    /// <param name="cancellationToken">Stops the comparison.</param>
    /// <returns>What the engine compares with the extraction's report.</returns>
    public static SheetExtractionEngine.ExtractVerification Verify(
        string sourcePath,
        string outputPath,
        IReadOnlyList<string> sheetNames,
        IReadOnlyDictionary<string, CellArea> keptRanges,
        bool keepVbaProject,
        CancellationToken cancellationToken)
    {
        using Package source = Package.Open(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read);
        using Package output = Package.Open(outputPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        OpenXmlExtractWorkbook sourceBook = OpenXmlExtractWorkbook.Read(source);
        OpenXmlExtractWorkbook outputBook = OpenXmlExtractWorkbook.Read(output);

        HashSet<string> requested = new(sheetNames, StringComparer.OrdinalIgnoreCase);
        OpenXmlSheet[] keptSource = [.. sourceBook.Sheets.Where(sheet => requested.Contains(sheet.Name))];
        OpenXmlSheet[] removedSource = [.. sourceBook.Sheets.Where(sheet => !requested.Contains(sheet.Name))];
        CompareSheetLists(sourceBook, outputBook, keptSource);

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

        HashSet<Uri> rewritten = [sourceBook.WorkbookPart.Uri, .. keptSource.Select(sheet => sheet.Part!.Uri)];
        HashSet<int> keptPositions = [.. keptSource.Select(sheet => sheet.Position)];
        rewritten.UnionWith(sourceBook.Tables.Where(table => keptPositions.Contains(table.Sheet)).Select(table => table.Part.Uri));
        PackagePart? sourceStrings = SharedStringsPart(sourceBook);
        PackagePart? outputStrings = SharedStringsPart(outputBook);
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
            removedSource.Select(sheet => sheet.RelationshipId),
            keptSource.Select(sheet => sheet.Part!),
            OpenXmlFormulaLocations.HasWorkbookSource,
            keepVbaProject);
        // The relationships of hyperlinks wholly outside a kept range go with them.
        List<(Uri Sheet, string Id)> droppedHyperlinks = [];
        foreach ((int position, CellArea range) in sourceRanges)
        {
            PackagePart part = sourceBook.Sheets[position].Part!;
            droppedHyperlinks.AddRange(DroppedHyperlinkRelationships(part, range, sourceBook.Sheets[position].Name).Select(id => (part.Uri, id)));
        }

        removable.UnionWith(droppedHyperlinks);
        ExtractPackageComparison.Compare(source, output, rewritten, removable);
        if (droppedHyperlinks.FirstOrDefault(link => output.GetPart(link.Sheet).RelationshipExists(link.Id)) is { Id: not null } left)
        {
            throw new ExtractVerificationException($"Relationship '{left.Id}' of a hyperlink wholly outside the kept range of '{left.Sheet}' remains.");
        }

        bool removedVbaProject = ExtractVbaProject.Verify(sourceBook.WorkbookPart, output, keepVbaProject);

        ExtractTaintModel sourceModel = sourceBook.CreateModel([]);
        ExtractTaintModel outputModel = outputBook.CreateModel([], userFunctionsRemoved: removedVbaProject, keptRanges: outputRanges);
        ReferenceChecker references = new(
            sourceBook,
            outputBook,
            sourceModel,
            outputModel,
            outputBook.CreateModel([], spillAnchorsFrozen: true, keptRanges: outputRanges));
        CellFindings findings = new();

        string[] sourceStringTable = LoadStrings(sourceStrings);
        string[] outputStringTable = LoadStrings(outputStrings);
        HashSet<int> usedOutputStrings = [];
        for (int index = 0; index < keptSource.Length; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OutputSheetCells cells = new(outputBook.Sheets[index], sourceStringTable, outputStringTable, usedOutputStrings, references, findings, outputRanges.Count > 0);
            if (outputRanges.TryGetValue(index, out CellArea? range))
            {
                CompareLimitedWorksheet(keptSource[index], cells, range, cancellationToken);
                OpenXmlKeptRange.CheckParts(outputBook.Sheets[index].Part!, range, outputBook.Sheets[index].Name);
            }
            else
            {
                CompareWorksheet(keptSource[index], cells, cancellationToken);
            }

            cells.CheckSharers();
        }

        if (usedOutputStrings.Count != outputStringTable.Length)
        {
            throw new ExtractVerificationException(
                $"The shared-string table keeps {outputStringTable.Length - usedOutputStrings.Count} strings no kept cell uses.");
        }

        int removedTableDefinitions = 0;
        foreach (OpenXmlTable table in outputBook.Tables)
        {
            removedTableDefinitions += CompareTable(source, table);
            foreach (XElement definition in LoadRoot(table.Part).Descendants()
                .Where(element => element.Name == Main + "calculatedColumnFormula" || element.Name == Main + "totalsRowFormula"))
            {
                references.Check(
                    $"table '{table.DisplayName}'",
                    definition.Value,
                    OpenXmlFormulaScanner.Scan(definition.Value),
                    table.Sheet,
                    isCellFormula: true,
                    shift: null);
            }
        }

        CompareDefinedNames(sourceBook, outputBook, removedSource.Select(sheet => sheet.Position), findings.FrozeArrayAnchor, sourceRanges);
        foreach (OpenXmlDefinedName name in outputBook.Names)
        {
            references.CheckDefinedName(
                $"defined name '{name.Info.Name}'",
                name.Element.Value,
                OpenXmlFormulaScanner.Scan(name.Element.Value, definedName: true),
                name.Info.LocalSheet);
        }

        FormulaLocationScan locations = OpenXmlFormulaLocations.Scan(
            output,
            outputBook,
            outputModel,
            Enumerable.Range(0, outputBook.Sheets.Count),
            cancellationToken);
        foreach (FormulaLocation location in locations.Locations.Where(location => location.Kind == FormulaLocationKind.Content))
        {
            references.Check(
                $"sheet '{outputBook.Sheets[location.Sheet].Name}' {location.Description}",
                location.Text,
                location.References,
                location.Sheet,
                isCellFormula: false,
                location.Shift);
        }

        // Recalculation on load would rebuild a kept data table from a frozen constant.
        if ((findings.RemovedFormulas > 0 || removedTableDefinitions > 0) && findings.KeptDataTable is { } dataTable)
        {
            throw new ExtractVerificationException(
                $"The {dataTable} keeps a data table, but other formulas were frozen.");
        }

        references.CheckSpill(findings.FrozeArrayAnchor);
        CheckNoExternalLinks(output, outputBook);
        CheckViews(outputBook);
        CheckPivotCaches(sourceBook, outputBook);
        return new SheetExtractionEngine.ExtractVerification(
            removedVbaProject,
            Array.AsReadOnly([.. keptSource
                .Where(sheet => sourceRanges.ContainsKey(sheet.Position))
                .Select(sheet => new SheetRange(sheet.Name, sourceRanges[sheet.Position]))]),
            findings.RemovedCells);
    }

    private static void CompareSheetLists(OpenXmlExtractWorkbook source, OpenXmlExtractWorkbook output, OpenXmlSheet[] kept)
    {
        if (output.Sheets.Count != kept.Length)
        {
            throw new ExtractVerificationException(
                $"The workbook has {output.Sheets.Count} sheets, but {kept.Length} were to be kept.");
        }

        for (int index = 0; index < kept.Length; index++)
        {
            OpenXmlSheet expected = kept[index];
            OpenXmlSheet actual = output.Sheets[index];
            if (actual.Kind != WorkbookSheetKind.Worksheet ||
                actual.Part?.Uri != expected.Part?.Uri ||
                CanonicalXml.Of(actual.Element, OpenXmlExtractWorkbook.Relationships + "id") !=
                    CanonicalXml.Of(expected.Element, OpenXmlExtractWorkbook.Relationships + "id"))
            {
                throw new ExtractVerificationException(
                    $"Sheet {index + 1} is '{actual.Name}', not the source sheet '{expected.Name}' unchanged.");
            }
        }

        HashSet<int> keptPositions = [.. kept.Select(sheet => sheet.Position)];
        foreach (OpenXmlSheet removed in source.Sheets.Where(sheet => !keptPositions.Contains(sheet.Position)))
        {
            if (removed.Part is { } part && output.WorkbookPart.Package.PartExists(part.Uri))
            {
                throw new ExtractVerificationException($"The part of removed sheet '{removed.Name}' remains.");
            }
        }
    }

    private static void CompareWorksheet(OpenXmlSheet source, OutputSheetCells cells, CancellationToken cancellationToken)
    {
        OpenXmlSheet output = cells.Sheet;
        using Stream sourceStream = source.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using Stream outputStream = output.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader sourceReader = XmlReader.Create(sourceStream, OpenXmlPartXml.ScanSettings);
        using XmlReader outputReader = XmlReader.Create(outputStream, OpenXmlPartXml.ScanSettings);
        using IEnumerator<WorksheetItem> expected = Items(sourceReader).GetEnumerator();
        using IEnumerator<WorksheetItem> actual = Items(outputReader).GetEnumerator();

        long items = 0;
        while (true)
        {
            bool hasExpected = expected.MoveNext();
            bool hasActual = actual.MoveNext();
            if (hasExpected != hasActual)
            {
                throw new ExtractVerificationException($"Worksheet '{output.Name}' has a different structure.");
            }

            if (!hasExpected)
            {
                break;
            }

            if (++items % 4096 == 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
            }

            WorksheetItem sourceItem = expected.Current;
            WorksheetItem outputItem = actual.Current;
            if (sourceItem.Cell is { } sourceCell)
            {
                XElement outputCell = outputItem.Cell ??
                    throw new ExtractVerificationException($"Worksheet '{output.Name}' lost cell '{(string?)sourceCell.Attribute("r")}'.");
                cells.Compare(sourceCell, outputCell, range: null);
                continue;
            }

            if (outputItem.Cell is not null || sourceItem.Token != outputItem.Token)
            {
                throw new ExtractVerificationException($"Worksheet '{output.Name}' changed at '{sourceItem.Token?.Name}'.");
            }
        }
    }

    // A limited sheet: the rows and cells, then the rest of the worksheet, each beside the source.
    private static void CompareLimitedWorksheet(OpenXmlSheet source, OutputSheetCells cells, CellArea range, CancellationToken cancellationToken)
    {
        OpenXmlSheet output = cells.Sheet;
        CellArea? extent = null;
        using (IEnumerator<XElement> outputRows = Rows(output.Part!).GetEnumerator())
        {
            long rows = 0;
            bool hasOutputRow = outputRows.MoveNext();
            foreach (XElement sourceRow in Rows(source.Part!))
            {
                if (++rows % 1024 == 0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                int row = RowNumber(sourceRow, output.Name);
                XElement[] sourceCells = [.. sourceRow.Elements(Main + "c")];
                XElement[] keptCells = [.. sourceCells.Where(cell => range.Contains(row, CellColumn(cell, row, output.Name)))];
                cells.Findings.RemovedCells += sourceCells.Length - keptCells.Length;

                // A deleted array anchor whose range reaches inside, or cannot be read, counts as
                // frozen: a spill reference to it must not survive.
                foreach (XElement deleted in sourceCells.Except(keptCells))
                {
                    XElement? formula = deleted.Element(Main + "f");
                    cells.Findings.FrozeArrayAnchor |= formula is not null && (string?)formula.Attribute("t") == "array" &&
                        !(CellArea.TryParse((string?)formula.Attribute("ref"), out CellArea? array) && !range.Intersects(array!));
                }
                if (row < range.FirstRow || row > range.LastRow)
                {
                    continue;
                }

                XElement outputRow = hasOutputRow && RowNumber(outputRows.Current, output.Name) == row
                    ? outputRows.Current
                    : throw Changed(output, $"lost row {row}, which is inside its kept range");
                hasOutputRow = outputRows.MoveNext();

                // A kept row may only lose a spans hint, which no longer holds once cells went.
                if (RowAttributes(sourceRow, keepSpans: outputRow.Attribute("spans") is not null) != RowAttributes(outputRow, keepSpans: true))
                {
                    throw Changed(output, $"changed the attributes of row {row}");
                }

                XElement[] outputCells = [.. outputRow.Elements(Main + "c")];
                if (outputCells.Length != keptCells.Length)
                {
                    throw Changed(output, $"does not keep exactly the cells of row {row} inside its kept range");
                }

                for (int index = 0; index < keptCells.Length; index++)
                {
                    cells.Compare(keptCells[index], outputCells[index], range);
                    CellArea cell = CellArea.Cell(row, CellColumn(outputCells[index], row, output.Name));
                    extent = extent?.Union(cell) ?? cell;
                }
            }

            if (hasOutputRow)
            {
                throw Changed(output, $"has row {(string?)outputRows.Current.Attribute("r")}, which is not a source row inside its kept range");
            }
        }

        CompareLimitedContent(source, output, range, extent);
    }

    // The worksheet children outside the cells: filtered lists keep source items, inside only;
    // everything else is identical; positions left in the output lie inside.
    private static void CompareLimitedContent(OpenXmlSheet source, OpenXmlSheet output, CellArea range, CellArea? extent)
    {
        (string sourceRoot, List<XElement> sourceContent, _) = Content(source.Part!);
        (string outputRoot, List<XElement> outputContent, int outputSheetData) = Content(output.Part!);
        if (sourceRoot != outputRoot)
        {
            throw Changed(output, "changed its root element");
        }

        // SpreadsheetML requires sheetData, even empty; the row comparison cannot see it missing.
        if (outputSheetData != 1)
        {
            throw Changed(output, $"has {outputSheetData} sheetData elements, not one");
        }

        int next = 0;
        foreach (XElement expected in sourceContent)
        {
            XElement? actual = next < outputContent.Count ? outputContent[next] : null;
            switch (OpenXmlKeptRange.Classify(expected))
            {
                case OpenXmlKeptRange.ContentKind.Dimension:
                    if (actual is null || actual.Name != expected.Name || Attributes(expected, "ref") != Attributes(actual, "ref") ||
                        !CellArea.TryParse((string?)actual.Attribute("ref"), out CellArea? dimension) || dimension != (extent ?? CellArea.Cell(1, 1)))
                    {
                        throw Changed(output, "does not give the extent of the cells it keeps as its dimension");
                    }

                    next++;
                    break;

                case OpenXmlKeptRange.ContentKind.WholeByPosition:
                    if (actual is not null && CanonicalXml.Of(actual) == CanonicalXml.Of(expected))
                    {
                        next++;
                    }
                    else if (!OpenXmlKeptRange.IsWhollyOutside(OpenXmlKeptRange.ItemAreas(expected, output.Name), range))
                    {
                        throw Changed(output, $"lost a conditional format at '{(string?)expected.Attribute("sqref")}' that was not wholly outside its kept range");
                    }

                    break;

                case OpenXmlKeptRange.ContentKind.Filtered:
                    if (actual is not null && actual.Name == expected.Name)
                    {
                        CompareFiltered(expected, actual, range, output.Name);
                        next++;
                    }
                    else
                    {
                        RequireDropped(expected, range, output.Name);
                    }

                    break;

                case OpenXmlKeptRange.ContentKind.Extensions:
                    if (actual is not null && actual.Name == expected.Name)
                    {
                        CompareExtensions(expected, actual, range, output.Name);
                        next++;
                    }
                    else
                    {
                        foreach (XElement extension in expected.Elements())
                        {
                            RequireDroppedExtension(extension, range, output.Name);
                        }
                    }

                    break;

                case OpenXmlKeptRange.ContentKind.PositionFree or OpenXmlKeptRange.ContentKind.RequiredInside:
                    if (actual is null || CanonicalXml.Of(actual) != CanonicalXml.Of(expected))
                    {
                        throw Changed(output, $"changed at '{expected.Name.LocalName}'");
                    }

                    next++;
                    break;

                default:
                    throw Changed(output, $"keeps '{expected.Name.LocalName}' content, which a limited sheet cannot have");
            }
        }

        if (next != outputContent.Count)
        {
            throw Changed(output, $"gained '{outputContent[next].Name.LocalName}' content");
        }

        foreach (XElement content in outputContent)
        {
            RequireInside(content, range, output.Name);
        }
    }

    // A filtered list's container is unchanged but for its count, which matches its items; each
    // output child is a source child unchanged, and each source item the output lacks lay wholly
    // outside.
    private static void CompareFiltered(XElement source, XElement output, CellArea range, string sheetName)
    {
        if (Attributes(source, "count") != Attributes(output, "count") ||
            ((string?)output.Attribute("count") is { } count && count != OpenXmlKeptRange.Items(output).Count().ToString(CultureInfo.InvariantCulture)))
        {
            throw new ExtractVerificationException($"Worksheet '{sheetName}' changed its '{source.Name.LocalName}'.");
        }

        HashSet<XElement> items = [.. OpenXmlKeptRange.Items(source)];
        XElement[] outputChildren = [.. output.Elements()];
        int next = 0;
        foreach (XElement child in source.Elements())
        {
            if (next < outputChildren.Length && CanonicalXml.Of(outputChildren[next]) == CanonicalXml.Of(child))
            {
                next++;
            }
            else if (!items.Contains(child) || !OpenXmlKeptRange.IsWhollyOutside(OpenXmlKeptRange.ItemAreas(child, sheetName), range))
            {
                throw new ExtractVerificationException(
                    $"Worksheet '{sheetName}' lost a '{child.Name.LocalName}' of its '{source.Name.LocalName}' that was not wholly outside its kept range.");
            }
        }

        if (next != outputChildren.Length)
        {
            throw new ExtractVerificationException($"Worksheet '{sheetName}' gained content in its '{source.Name.LocalName}'.");
        }
    }

    private static void CompareExtensions(XElement source, XElement output, CellArea range, string sheetName)
    {
        if (Attributes(source) != Attributes(output))
        {
            throw new ExtractVerificationException($"Worksheet '{sheetName}' changed its extension list.");
        }

        XElement[] outputExtensions = [.. output.Elements()];
        int next = 0;
        foreach (XElement extension in source.Elements())
        {
            XElement? actual = next < outputExtensions.Length ? outputExtensions[next] : null;
            bool filtered = OpenXmlKeptRange.ClassifyExtension(extension) == OpenXmlKeptRange.ContentKind.Filtered;
            if (actual is not null && filtered && Attributes(actual) == Attributes(extension) &&
                actual.Elements().Count() == 1 && actual.Elements().Single().Name == extension.Elements().Single().Name)
            {
                CompareFiltered(extension.Elements().Single(), actual.Elements().Single(), range, sheetName);
                next++;
            }
            else if (actual is not null && !filtered && CanonicalXml.Of(actual) == CanonicalXml.Of(extension))
            {
                next++;
            }
            else
            {
                RequireDroppedExtension(extension, range, sheetName);
            }
        }

        if (next != outputExtensions.Length)
        {
            throw new ExtractVerificationException($"Worksheet '{sheetName}' gained an extension.");
        }
    }

    private static void RequireDroppedExtension(XElement extension, CellArea range, string sheetName)
    {
        if (OpenXmlKeptRange.ClassifyExtension(extension) != OpenXmlKeptRange.ContentKind.Filtered)
        {
            throw new ExtractVerificationException($"Worksheet '{sheetName}' lost an extension ('{(string?)extension.Attribute("uri")}').");
        }

        RequireDropped(extension.Elements().Single(), range, sheetName);
    }

    // A filtered list the output lacks: every item lay wholly outside.
    private static void RequireDropped(XElement list, CellArea range, string sheetName)
    {
        if (OpenXmlKeptRange.Items(list).Any(item => !OpenXmlKeptRange.IsWhollyOutside(OpenXmlKeptRange.ItemAreas(item, sheetName), range)))
        {
            throw new ExtractVerificationException(
                $"Worksheet '{sheetName}' lost its '{list.Name.LocalName}', which held content not wholly outside its kept range.");
        }
    }

    // Every position the output keeps outside the cells lies inside the range.
    private static void RequireInside(XElement content, CellArea range, string sheetName)
    {
        void Inside(string what, IEnumerable<CellArea> areas)
        {
            if (!areas.All(range.Contains))
            {
                throw new ExtractVerificationException($"Worksheet '{sheetName}' keeps a {what} that is not fully inside its kept range {range}.");
            }
        }

        void ItemsInside(XElement list)
        {
            foreach (XElement item in OpenXmlKeptRange.Items(list))
            {
                Inside(item.Name.LocalName, OpenXmlKeptRange.ItemAreas(item, sheetName));
            }
        }

        void RequiredInside(XElement element)
        {
            foreach ((string what, CellArea area) in OpenXmlKeptRange.RequiredAreas(element, sheetName))
            {
                Inside(what, [area]);
            }
        }

        switch (OpenXmlKeptRange.Classify(content))
        {
            case OpenXmlKeptRange.ContentKind.Filtered:
                ItemsInside(content);
                break;
            case OpenXmlKeptRange.ContentKind.WholeByPosition:
                Inside("conditional format", OpenXmlKeptRange.ItemAreas(content, sheetName));
                break;
            case OpenXmlKeptRange.ContentKind.RequiredInside:
                RequiredInside(content);
                break;
            case OpenXmlKeptRange.ContentKind.Extensions:
                foreach (XElement extension in content.Elements())
                {
                    switch (OpenXmlKeptRange.ClassifyExtension(extension))
                    {
                        case OpenXmlKeptRange.ContentKind.Filtered:
                            ItemsInside(extension.Elements().Single());
                            break;
                        case OpenXmlKeptRange.ContentKind.RequiredInside:
                            RequiredInside(extension.Elements().Single());
                            break;
                        case OpenXmlKeptRange.ContentKind.Unsupported:
                            throw new ExtractVerificationException($"Worksheet '{sheetName}' keeps an extension a limited sheet cannot have.");
                    }
                }

                break;
        }
    }

    // The relationships of a limited source sheet's hyperlinks that lie wholly outside its range
    // and that no other hyperlink uses: the output may drop them.
    private static IEnumerable<string> DroppedHyperlinkRelationships(PackagePart sheet, CellArea range, string sheetName)
    {
        HashSet<string> kept = new(StringComparer.Ordinal);
        HashSet<string> dropped = new(StringComparer.Ordinal);
        foreach (XElement hyperlinks in Content(sheet).Content.Where(content => content.Name == Main + "hyperlinks"))
        {
            foreach (XElement hyperlink in OpenXmlKeptRange.Items(hyperlinks))
            {
                if ((string?)hyperlink.Attribute(OpenXmlExtractWorkbook.Relationships + "id") is { Length: > 0 } id)
                {
                    (OpenXmlKeptRange.IsWhollyOutside(OpenXmlKeptRange.ItemAreas(hyperlink, sheetName), range) ? dropped : kept).Add(id);
                }
            }
        }

        return dropped.Where(id => !kept.Contains(id));
    }

    // The worksheet's root element, with its attributes, its children other than sheetData, and
    // how many sheetData children it has.
    private static (string Root, List<XElement> Content, int SheetData) Content(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        reader.MoveToContent();
        List<string> attributes = [];
        if (reader.MoveToFirstAttribute())
        {
            do
            {
                if (reader.NamespaceURI != "http://www.w3.org/2000/xmlns/")
                {
                    attributes.Add($"{{{reader.NamespaceURI}}}{reader.LocalName}={reader.Value}");
                }
            }
            while (reader.MoveToNextAttribute());

            reader.MoveToElement();
        }

        attributes.Sort(StringComparer.Ordinal);
        string root = $"{{{reader.NamespaceURI}}}{reader.LocalName}\u0001{string.Join('\u0001', attributes)}";
        List<XElement> content = [];
        int sheetData = 0;
        reader.Read();
        while (!reader.EOF && reader.Depth >= 1)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
            }
            else if (reader.LocalName == "sheetData" && reader.NamespaceURI == Main.NamespaceName)
            {
                sheetData++;
                reader.Skip();
            }
            else
            {
                content.Add((XElement)XNode.ReadFrom(reader));
            }
        }

        return (root, content, sheetData);
    }

    // The rows of a limited sheet's sheetData. Anything else there, or in a row besides its cells,
    // fails: nothing places it within the kept range.
    private static IEnumerable<XElement> Rows(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        bool inSheetData = false;
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1)
            {
                inSheetData = reader.LocalName == "sheetData" && reader.NamespaceURI == Main.NamespaceName;
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.Depth == 2 && inSheetData)
            {
                if (reader.LocalName != "row" || reader.NamespaceURI != Main.NamespaceName)
                {
                    throw new ExtractVerificationException(
                        $"The worksheet '{part.Uri}' of a limited sheet has '{reader.Name}' in its sheetData, which is not a row.");
                }

                XElement row = (XElement)XNode.ReadFrom(reader);
                if (row.Elements().FirstOrDefault(child => child.Name != Main + "c") is { } other)
                {
                    throw new ExtractVerificationException(
                        $"The worksheet '{part.Uri}' of a limited sheet has '{other.Name.LocalName}' in row {(string?)row.Attribute("r")}, which is not a cell.");
                }

                yield return row;
                continue;
            }

            reader.Read();
        }
    }

    private static int RowNumber(XElement row, string sheetName) =>
        int.TryParse((string?)row.Attribute("r"), NumberStyles.None, CultureInfo.InvariantCulture, out int number)
            ? number
            : throw new ExtractVerificationException($"Worksheet '{sheetName}' has a row without a number on a limited sheet.");

    private static int CellColumn(XElement cell, int row, string sheetName) =>
        CellArea.TryParse((string?)cell.Attribute("r"), out CellArea? position) && position.FirstRow == row && position.LastRow == row &&
            position.FirstColumn == position.LastColumn
            ? position.FirstColumn
            : throw new ExtractVerificationException($"Worksheet '{sheetName}' has a cell without a readable reference in row {row}.");

    private static string RowAttributes(XElement row, bool keepSpans) =>
        string.Join(
            '\u0001',
            row.Attributes()
                .Where(attribute => !attribute.IsNamespaceDeclaration && (keepSpans || attribute.Name != "spans"))
                .Select(attribute => $"{attribute.Name}={attribute.Value}")
                .Order(StringComparer.Ordinal));

    private static ExtractVerificationException Changed(OpenXmlSheet sheet, string what) => new($"Worksheet '{sheet.Name}' {what}.");

    // Returns the source formula the output cell lost, or null when it kept everything.
    private static XElement? CompareCell(
        string sheetName,
        XElement source,
        XElement output,
        string[] sourceStrings,
        string[] outputStrings,
        HashSet<int> usedOutputStrings)
    {
        string reference = (string?)source.Attribute("r") ?? "without a reference";
        ExtractVerificationException Changed(string what) =>
            new($"Worksheet '{sheetName}', cell '{reference}' {what}.");

        if (Attributes(source) != Attributes(output))
        {
            throw Changed("changed its attributes");
        }

        bool sharedString = (string?)source.Attribute("t") == "s";
        XElement[] outputChildren = [.. output.Elements()];
        int next = 0;
        XElement? removedFormula = null;
        foreach (XElement child in source.Elements())
        {
            if (next < outputChildren.Length && outputChildren[next].Name == child.Name)
            {
                XElement outputChild = outputChildren[next++];
                if (sharedString && child.Name == Main + "v")
                {
                    string sourceText = StringAt(sourceStrings, child.Value) ?? throw Changed("uses a shared string the source does not have");
                    int outputIndex = ParseIndex(outputChild.Value) ?? -1;
                    string outputText = StringAt(outputStrings, outputChild.Value) ?? throw Changed("uses a shared string the output does not have");
                    if (sourceText != outputText)
                    {
                        throw Changed("shows a different shared string");
                    }

                    usedOutputStrings.Add(outputIndex);
                }
                else if (CanonicalXml.Of(child) != CanonicalXml.Of(outputChild))
                {
                    throw Changed($"changed its '{child.Name.LocalName}'");
                }
            }
            else if (child.Name == Main + "f")
            {
                removedFormula = child;
            }
            else
            {
                throw Changed($"lost its '{child.Name.LocalName}'");
            }
        }

        if (next != outputChildren.Length)
        {
            throw Changed("gained content");
        }

        if (removedFormula is not null &&
            !CachedFormulaValue.IsPresent(output.Element(Main + "v")?.Value, (string?)output.Attribute("t") == "str"))
        {
            throw Changed("lost its formula without a saved value");
        }

        return removedFormula;
    }

    // Returns the formula definitions the table lost.
    private static int CompareTable(Package source, OpenXmlTable outputTable)
    {
        if (!source.PartExists(outputTable.Part.Uri))
        {
            throw new ExtractVerificationException($"Table part '{outputTable.Part.Uri}' was added.");
        }

        int removed = 0;
        CompareAllowingRemovedDefinitions(
            LoadRoot(source.GetPart(outputTable.Part.Uri)),
            LoadRoot(outputTable.Part),
            $"table '{outputTable.DisplayName}'",
            ref removed);
        return removed;
    }

    private static void CompareAllowingRemovedDefinitions(XElement source, XElement output, string owner, ref int removed)
    {
        if (source.Name != output.Name || Attributes(source) != Attributes(output))
        {
            throw new ExtractVerificationException($"The {owner} changed at '{source.Name.LocalName}'.");
        }

        XElement[] outputChildren = [.. output.Elements()];
        int next = 0;
        foreach (XElement child in source.Elements())
        {
            if (next < outputChildren.Length && outputChildren[next].Name == child.Name)
            {
                CompareAllowingRemovedDefinitions(child, outputChildren[next++], owner, ref removed);
            }
            else if (child.Name == Main + "calculatedColumnFormula" || child.Name == Main + "totalsRowFormula")
            {
                removed++;
            }
            else
            {
                throw new ExtractVerificationException($"The {owner} lost '{child.Name.LocalName}'.");
            }
        }

        if (next != outputChildren.Length ||
            (!source.HasElements && source.Value != output.Value))
        {
            throw new ExtractVerificationException($"The {owner} changed at '{source.Name.LocalName}'.");
        }
    }

    // Every output name is a source name unchanged, and every source name survives unless it is
    // local to a removed sheet or tainted, by the source and the frozen anchors the output shows.
    private static void CompareDefinedNames(
        OpenXmlExtractWorkbook source,
        OpenXmlExtractWorkbook output,
        IEnumerable<int> removedSheets,
        bool frozeArrayAnchor,
        IReadOnlyDictionary<int, CellArea> sourceRanges)
    {
        HashSet<string> sourceNames = [.. source.Names.Select(name => DescribeName(source, name))];
        HashSet<string> outputNames = [];
        foreach (OpenXmlDefinedName name in output.Names)
        {
            string described = DescribeName(output, name);
            if (!sourceNames.Contains(described))
            {
                throw new ExtractVerificationException($"Defined name '{name.Info.Name}' is not a source name unchanged.");
            }

            outputNames.Add(described);
        }

        ExtractTaintModel model = source.CreateModel(removedSheets, frozeArrayAnchor, keptRanges: sourceRanges);
        for (int index = 0; index < source.Names.Count; index++)
        {
            if (!model.IsNameTainted(index) && !outputNames.Contains(DescribeName(source, source.Names[index])))
            {
                throw new ExtractVerificationException(
                    $"Defined name '{source.Names[index].Info.Name}' was removed, but it reads only what the output keeps.");
            }
        }
    }

    // A name's identity and definition, with its scope by sheet name since positions shift.
    private static string DescribeName(OpenXmlExtractWorkbook workbook, OpenXmlDefinedName name) =>
        $"{(name.Info.LocalSheet is int local ? workbook.Sheets[local].Name : string.Empty)}\u0001{CanonicalXml.Of(name.Element, "localSheetId")}";

    private static void CheckNoExternalLinks(Package output, OpenXmlExtractWorkbook workbook)
    {
        if (workbook.Document.Root!.Element(Main + "externalReferences") is not null ||
            output.GetParts().Any(part => part.ContentType == ExternalLinkContentType))
        {
            throw new ExtractVerificationException("A link to another workbook remains.");
        }
    }

    private static void CheckViews(OpenXmlExtractWorkbook workbook)
    {
        foreach (XElement view in workbook.Document.Root!.Element(Main + "bookViews")?.Elements(Main + "workbookView") ?? [])
        {
            int active = ParseIndex((string?)view.Attribute("activeTab") ?? "0") ?? -1;
            if (active < 0 || active >= workbook.Sheets.Count || !workbook.Sheets[active].Visible)
            {
                throw new ExtractVerificationException("The active sheet is not a visible kept sheet.");
            }
        }
    }

    // Every pivot table on a kept sheet names its cache by cacheId; the workbook's entry with that
    // id must remain, point at the cache definition the table itself relates to, and be the cache
    // part the source workbook listed for that id.
    private static void CheckPivotCaches(OpenXmlExtractWorkbook source, OpenXmlExtractWorkbook output)
    {
        Dictionary<string, Uri?> sourceCaches = ListedPivotCaches(source);
        Dictionary<string, Uri?> outputCaches = ListedPivotCaches(output);
        foreach (OpenXmlSheet sheet in output.Sheets)
        {
            foreach (PackagePart pivotTable in OpenXmlStyleReader.GetRelatedParts(sheet.Part!, OpenXmlExtractWorkbook.PivotTableRelationship))
            {
                string cacheId = (string?)LoadRoot(pivotTable).Attribute("cacheId") ?? string.Empty;
                Uri? cacheDefinition = OpenXmlStyleReader
                    .GetRelatedParts(pivotTable, OpenXmlExtractWorkbook.PivotCacheDefinitionRelationship)
                    .SingleOrDefault()?.Uri;
                if (!outputCaches.TryGetValue(cacheId, out Uri? listed) || listed is null || listed != cacheDefinition)
                {
                    throw new ExtractVerificationException(
                        $"Pivot table '{pivotTable.Uri}' on sheet '{sheet.Name}' uses cache {cacheId}, which the workbook does not list for its cache.");
                }

                if (!sourceCaches.TryGetValue(cacheId, out Uri? before) || before != listed)
                {
                    throw new ExtractVerificationException(
                        $"Pivot table '{pivotTable.Uri}' on sheet '{sheet.Name}' uses cache {cacheId}, which now names another cache than in the source.");
                }
            }
        }
    }

    private static Dictionary<string, Uri?> ListedPivotCaches(OpenXmlExtractWorkbook workbook)
    {
        XName relationshipId = OpenXmlExtractWorkbook.Relationships + "id";
        Dictionary<string, Uri?> caches = new(StringComparer.Ordinal);
        foreach (XElement cache in workbook.Document.Root!.Descendants().Where(element => element.Name.LocalName == "pivotCache"))
        {
            string? id = (string?)cache.Attribute("cacheId");
            string? relationship = (string?)cache.Attribute(relationshipId);
            caches[id ?? string.Empty] = relationship is not null && workbook.WorkbookPart.RelationshipExists(relationship)
                ? PackUriHelper.ResolvePartUri(workbook.WorkbookPart.Uri, workbook.WorkbookPart.GetRelationship(relationship).TargetUri)
                : null;
        }

        return caches;
    }

    private static IEnumerable<WorksheetItem> Items(XmlReader reader)
    {
        reader.Read();
        while (!reader.EOF)
        {
            switch (reader.NodeType)
            {
                case XmlNodeType.Element when reader.LocalName == "c" && reader.NamespaceURI == Main.NamespaceName:
                    // Reading the cell leaves the reader on the node after it.
                    yield return new WorksheetItem(null, (XElement)XNode.ReadFrom(reader));
                    continue;

                case XmlNodeType.Element:
                    bool empty = reader.IsEmptyElement;
                    string name = $"{{{reader.NamespaceURI}}}{reader.LocalName}";
                    List<string> attributes = [];
                    if (reader.MoveToFirstAttribute())
                    {
                        do
                        {
                            if (reader.NamespaceURI != "http://www.w3.org/2000/xmlns/")
                            {
                                attributes.Add($"{{{reader.NamespaceURI}}}{reader.LocalName}={reader.Value}");
                            }
                        }
                        while (reader.MoveToNextAttribute());

                        reader.MoveToElement();
                    }

                    attributes.Sort(StringComparer.Ordinal);
                    yield return new WorksheetItem(new XmlToken(XmlNodeType.Element, name, string.Join('\u0001', attributes)), null);
                    if (empty)
                    {
                        yield return new WorksheetItem(new XmlToken(XmlNodeType.EndElement, name, string.Empty), null);
                    }

                    break;

                case XmlNodeType.EndElement:
                    yield return new WorksheetItem(
                        new XmlToken(XmlNodeType.EndElement, $"{{{reader.NamespaceURI}}}{reader.LocalName}", string.Empty),
                        null);
                    break;

                case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace:
                    yield return new WorksheetItem(new XmlToken(XmlNodeType.Text, string.Empty, reader.Value), null);
                    break;
            }

            reader.Read();
        }
    }

    private static string Attributes(XElement element, string? except = null) =>
        string.Join(
            '\u0001',
            element.Attributes()
                .Where(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != except)
                .Select(attribute => $"{attribute.Name}={attribute.Value}")
                .Order(StringComparer.Ordinal));

    // Streams the table entry by entry, keeping only each entry's canonical text.
    private static string[] LoadStrings(PackagePart? part)
    {
        if (part is null)
        {
            return [];
        }

        List<string> strings = [];
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        reader.MoveToContent();
        reader.Read();
        while (!reader.EOF)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
                reader.NamespaceURI == Main.NamespaceName && reader.LocalName == "si")
            {
                // Reading the entry leaves the reader on the node after it.
                strings.Add(CanonicalXml.Of((XElement)XNode.ReadFrom(reader)));
                continue;
            }

            reader.Read();
        }

        return [.. strings];
    }

    private static string? StringAt(string[] strings, string value) =>
        ParseIndex(value) is int index && index < strings.Length ? strings[index] : null;

    private static int? ParseIndex(string value) =>
        int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) ? index : null;

    private static PackagePart? SharedStringsPart(OpenXmlExtractWorkbook workbook) =>
        OpenXmlStyleReader
            .GetRelatedParts(workbook.WorkbookPart, OpenXmlExtractWorkbook.SharedStringsRelationship)
            .SingleOrDefault();

    private static XElement LoadRoot(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        return XDocument.Load(reader).Root ?? throw new ExtractVerificationException($"Part '{part.Uri}' has no root element.");
    }

    private sealed record XmlToken(XmlNodeType Kind, string Name, string Content);

    private sealed record WorksheetItem(XmlToken? Token, XElement? Cell);

    /// <summary>
    /// Compares the cells of one kept worksheet with their source cells, checks each kept formula's
    /// references, and records what the comparison finds.
    /// </summary>
    private sealed class OutputSheetCells(
        OpenXmlSheet sheet,
        string[] sourceStrings,
        string[] outputStrings,
        HashSet<int> usedOutputStrings,
        ReferenceChecker references,
        CellFindings findings,
        bool anySheetLimited)
    {
        // The range each group's master gives in its ref attribute, null when it cannot be read.
        private readonly Dictionary<string, CellArea?> masters = new(StringComparer.Ordinal);
        private readonly HashSet<string> sharers = new(StringComparer.Ordinal);
        private readonly List<(string Group, string? Reference)> sharingCells = [];

        public OpenXmlSheet Sheet => sheet;

        public CellFindings Findings => findings;

        /// <summary>Compares a source cell with the output cell that keeps it; on a limited sheet also checks its formula's range.</summary>
        public void Compare(XElement sourceCell, XElement outputCell, CellArea? range)
        {
            if (CompareCell(sheet.Name, sourceCell, outputCell, sourceStrings, outputStrings, usedOutputStrings) is { } removed)
            {
                findings.RemovedFormulas++;
                findings.FrozeArrayAnchor |= (string?)removed.Attribute("t") == "array";
            }

            if (outputCell.Element(Main + "f") is not { } formula)
            {
                return;
            }

            string where = $"worksheet '{sheet.Name}' cell '{(string?)outputCell.Attribute("r")}'";
            string? type = (string?)formula.Attribute("t");
            if (type == "dataTable")
            {
                findings.KeptDataTable ??= where;
            }

            CellArea? covered = CellArea.TryParse((string?)formula.Attribute("ref"), out CellArea? area) ? area : null;
            if (type == "shared")
            {
                string group = (string?)formula.Attribute("si") ?? string.Empty;
                if (formula.Value.Length > 0)
                {
                    masters[group] = covered;
                }
                else
                {
                    sharers.Add(group);
                }

                sharingCells.Add((group, (string?)outputCell.Attribute("r")));
            }

            bool crosses = range is not null && type switch
            {
                "shared" => formula.Attribute("ref") is not null && (covered is null || !range.Contains(covered)),
                "array" => covered is null || !range.Contains(covered),
                "dataTable" => !OpenXmlKeptRange.DataTableInside(formula, range),
                _ => false,
            };
            if (crosses)
            {
                throw new ExtractVerificationException($"The {where} keeps a {type} formula whose cells are not fully inside the kept range {range}.");
            }

            if (formula.Value.Length > 0)
            {
                // A shared formula is written for its own cell and applies over the group's range.
                ReferenceShift? shift = type != "shared"
                    ? ReferenceShift.None
                    : covered is not null && CellArea.TryParse((string?)outputCell.Attribute("r"), out CellArea? anchor)
                        ? ReferenceShift.Over(covered, anchor.FirstRow, anchor.FirstColumn)
                        : null;
                references.Check(where, formula.Value, OpenXmlFormulaScanner.Scan(formula.Value), sheet.Position, isCellFormula: true, shift);
            }
        }

        /// <summary>
        /// Fails when a cell shares a formula whose definition the output no longer has, or, while
        /// any sheet is limited, lies outside the range its master gives: shared references are
        /// checked by the hull over that range, which would not cover such a cell.
        /// </summary>
        public void CheckSharers()
        {
            if (sharers.FirstOrDefault(group => !masters.ContainsKey(group)) is { } orphan)
            {
                throw new ExtractVerificationException(
                    $"Worksheet '{sheet.Name}' has cells sharing formula {orphan}, whose definition was removed.");
            }

            if (!anySheetLimited)
            {
                return;
            }

            foreach ((string group, string? reference) in sharingCells)
            {
                if (masters[group] is not { } covered || !CellArea.TryParse(reference, out CellArea? cell) || !covered.Contains(cell))
                {
                    throw new ExtractVerificationException(
                        $"Worksheet '{sheet.Name}' cell '{reference}' shares formula {group} but lies outside the range its definition covers.");
                }
            }
        }
    }

    /// <summary>What the cell comparison found across the kept worksheets.</summary>
    private sealed class CellFindings
    {
        /// <summary>Gets or sets the source cells of limited sheets that the output does not have.</summary>
        public int RemovedCells { get; set; }

        /// <summary>Gets or sets the cells that lost their formula.</summary>
        public int RemovedFormulas { get; set; }

        /// <summary>Gets or sets a value indicating whether an array formula lost its formula.</summary>
        public bool FrozeArrayAnchor { get; set; }

        /// <summary>Gets or sets where the first kept data-table formula is, if any.</summary>
        public string? KeptDataTable { get; set; }
    }

    /// <summary>Checks that a location of the output reads only what the output has.</summary>
    /// <param name="spillModel">The output model with every use of the spill operator tainted.</param>
    private sealed class ReferenceChecker(
        OpenXmlExtractWorkbook sourceBook,
        OpenXmlExtractWorkbook outputBook,
        ExtractTaintModel sourceModel,
        ExtractTaintModel outputModel,
        ExtractTaintModel spillModel)
    {
        private string? spillUser;

        /// <summary>Fails when a frozen array anchor leaves a spill reference behind.</summary>
        public void CheckSpill(bool frozeArrayAnchor)
        {
            if (frozeArrayAnchor && spillUser is not null)
            {
                throw new ExtractVerificationException(
                    $"The {spillUser} uses the spill operator, but an array formula was frozen and no longer spills.");
            }
        }

        /// <summary>Checks a formula located on <paramref name="outputSheet"/>, whose relative coordinates move by <paramref name="shift"/>.</summary>
        public void Check(string where, string text, FormulaReferences references, int? outputSheet, bool isCellFormula, ReferenceShift? shift) =>
            Check(
                where,
                text,
                references,
                outputSheet,
                isCellFormula,
                outputModel.Classify(references, outputSheet, shift),
                spillModel.Classify(references, outputSheet, shift));

        /// <summary>Checks a defined name's definition, by the rules for names.</summary>
        public void CheckDefinedName(string where, string text, FormulaReferences references, int? localSheet) =>
            Check(
                where,
                text,
                references,
                localSheet,
                isCellFormula: false,
                outputModel.ClassifyDefinedName(references, localSheet),
                spillModel.ClassifyDefinedName(references, localSheet));

        private void Check(
            string where,
            string text,
            FormulaReferences references,
            int? outputSheet,
            bool isCellFormula,
            FormulaTaint taint,
            FormulaTaint spillTaint)
        {
            if (taint.Tainted)
            {
                throw new ExtractVerificationException(
                    $"The {where} reads a sheet or workbook the output does not have, a cell outside a kept range, or cannot be read: '{text}'.");
            }

            if (isCellFormula && taint.CallsIndirect)
            {
                throw new ExtractVerificationException($"The {where} calls INDIRECT but was kept: '{text}'.");
            }

            if (isCellFormula && taint.CallsUserFunction)
            {
                throw new ExtractVerificationException(
                    $"The {where} calls a function of the removed VBA project but was kept: '{text}'.");
            }

            // Directly or through a defined name.
            if (spillTaint.Tainted)
            {
                spillUser ??= $"{where} ('{text}')";
            }

            // The output's own order cannot show a removed middle sheet; the source's can.
            if (sourceModel.SpansSheetMissingFrom(references, outputModel))
            {
                throw new ExtractVerificationException(
                    $"The {where} spans sheets of the source that the output does not have: '{text}'.");
            }

            int? sourceSheet = outputSheet is int position ? sourceModel.FindSheet(outputBook.Sheets[position].Name) : null;
            foreach (NameReference name in references.Names)
            {
                int? inOutput = outputModel.ResolveName(name, outputSheet);
                int? inSource = sourceModel.ResolveName(name, sourceSheet);
                if (inOutput is null)
                {
                    if (inSource is not null)
                    {
                        throw new ExtractVerificationException($"The {where} uses defined name '{name.Name}', which was removed.");
                    }

                    // An identifier that is no name may be a table; one whose table was removed
                    // would now read nothing.
                    if (name.Sheet is null && sourceModel.FindTable(name.Name) is not null && outputModel.FindTable(name.Name) is null)
                    {
                        throw new ExtractVerificationException($"The {where} uses table '{name.Name}', which was removed.");
                    }

                    continue;
                }

                if (inSource is null ||
                    DescribeName(outputBook, outputBook.Names[inOutput.Value]) != DescribeName(sourceBook, sourceBook.Names[inSource.Value]))
                {
                    throw new ExtractVerificationException($"The {where} uses defined name '{name.Name}', which now means something else.");
                }
            }
        }
    }
}
