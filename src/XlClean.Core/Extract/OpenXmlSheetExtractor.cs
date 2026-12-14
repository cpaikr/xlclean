namespace XlClean.Core.Extract;

using System.Globalization;
using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;
using XlClean.Core.Styles;

/// <summary>
/// Removes every sheet but the kept ones from a staged .xlsx or .xlsm copy and freezes what the
/// kept sheets read from the rest.
/// </summary>
/// <remarks>
/// <para>
/// Parts are rewritten through System.IO.Packaging, as the style rewriter does, so no part the
/// extraction does not own is loaded or re-serialized. Worksheets are streamed twice: pass 1
/// collects tainted shared-formula groups and the shared strings in use, pass 2 writes each cell
/// with tainted formulas removed and shared-string indices remapped. Everything else in a
/// worksheet is written back as read.
/// </para>
/// <para>
/// A limited sheet (plans/extract-range.md) is read the same way. Pass 1 also judges each shared
/// group by the hull of its shifted references, and while any sheet is limited, on every kept
/// sheet, freezes a group with a cell outside its master's <c>ref</c>, which that hull does not
/// cover. It also counts the cells outside the kept range, and
/// checks the rest of the worksheet with <see cref="OpenXmlKeptRange"/>; pass 2 drops the rows and
/// cells outside, the content <see cref="OpenXmlKeptRange"/> drops, and row <c>spans</c> hints
/// that no longer hold, and sets the dimension to the cells that remain.
/// </para>
/// <para>
/// Locations outside the cells, table formula definitions, and every kept sheet's shared formulas
/// are judged before the first part changes, because some decisions need the whole workbook: a
/// data table is frozen when anything else is, and every use of the spill operator is frozen when
/// a dynamic-array anchor is. Pass 1 then runs again with that rule, which only adds frozen
/// formulas, so a second run settles it. A formula to freeze that has no saved value is found
/// while its sheet is written. Either way a failed file publishes nothing, because the staged
/// copy is deleted.
/// </para>
/// </remarks>
internal static class OpenXmlSheetExtractor
{
    private const string ExtendedPropertiesNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

    private static readonly XNamespace Main = OpenXmlExtractWorkbook.Main;

    private static readonly HashSet<string> UnsupportedContentTypes = new(StringComparer.Ordinal)
    {
        "application/vnd.ms-excel.slicer+xml",
        "application/vnd.ms-excel.slicerCache+xml",
        "application/vnd.ms-excel.timeline+xml",
        "application/vnd.ms-excel.timelineCache+xml",
    };

    // calcPr follows the last of these that is present, in schema order.
    private static readonly string[] CalculationAnchors = ["definedNames", "externalReferences", "functionGroups", "sheets"];

    public static SheetExtractionEngine.SheetExtractionReport Transform(
        WorkbookFile file,
        IReadOnlyList<string> sheetNames,
        IReadOnlyDictionary<string, CellArea> keptRanges,
        bool keepVbaProject,
        CancellationToken cancellationToken)
    {
        using Package package = Package.Open(file.Path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        HashSet<Uri> reachableBefore = OpenXmlExtractWorkbook.ReachableParts(package);
        OpenXmlExtractWorkbook workbook = OpenXmlExtractWorkbook.Read(package);
        RejectUnsupportedParts(package, workbook);

        SheetSelection selection = SheetSelection.Choose([.. workbook.Sheets.Select(sheet => sheet.Info)], sheetNames, keptRanges);
        HashSet<int> kept = [.. selection.Kept];

        // Without the project, a call to a function it may define shows #NAME? after recalculation.
        bool userFunctionsRemoved = !keepVbaProject && ExtractVbaProject.ProjectRelationships(workbook.WorkbookPart).Any();
        ExtractTaintModel model = workbook.CreateModel(selection.Removed, userFunctionsRemoved: userFunctionsRemoved, keptRanges: selection.KeptRanges);

        PackagePart? sharedStrings = OpenXmlStyleReader
            .GetRelatedParts(workbook.WorkbookPart, OpenXmlExtractWorkbook.SharedStringsRelationship)
            .SingleOrDefault();
        HashSet<int> usedStrings = [];
        long stringReferences = 0;
        Dictionary<int, SheetPlan> plans = ReadSheets(workbook, selection, model, usedStrings, ref stringReferences, cancellationToken);

        // A frozen dynamic-array anchor no longer spills, so every spill reference freezes too.
        if (plans.Values.Any(plan => plan.FreezesArrayAnchor))
        {
            model = workbook.CreateModel(selection.Removed, spillAnchorsFrozen: true, userFunctionsRemoved, selection.KeptRanges);
            usedStrings.Clear();
            stringReferences = 0;
            plans = ReadSheets(workbook, selection, model, usedStrings, ref stringReferences, cancellationToken);
        }

        foreach ((int sheet, CellArea range) in selection.KeptRanges)
        {
            OpenXmlKeptRange.CheckParts(workbook.Sheets[sheet].Part!, range, workbook.Sheets[sheet].Name);
        }

        ExtractTaintModel? withoutRanges = selection.KeptRanges.Count > 0
            ? workbook.CreateModel(selection.Removed, model.SpillAnchorsFrozen, userFunctionsRemoved)
            : null;
        (int hyperlinksToRemovedSheets, int hyperlinksOutsideRanges, int indirectLocations, int userFunctionLocations) =
            CheckLocations(package, workbook, model, withoutRanges, selection, cancellationToken, out IReadOnlySet<Uri> usedPivotCaches);

        TableRewrite[] tableRewrites = [.. workbook.Tables
            .Where(table => kept.Contains(table.Sheet))
            .Select(table => PlanTable(table, model))];
        int removedCells = plans.Values.Sum(plan => plan.Limit?.RemovedCells ?? 0);
        int removedTableFormulas = tableRewrites.Sum(table => table.Removed);

        // A what-if data table recalculates on load from cells that may now be frozen.
        bool freezeDataTables = removedTableFormulas > 0 || plans.Values.Any(plan => plan.FreezesAny);

        Dictionary<int, int> stringMap = usedStrings.Order()
            .Select((oldIndex, newIndex) => (oldIndex, newIndex))
            .ToDictionary(pair => pair.oldIndex, pair => pair.newIndex);
        if (sharedStrings is null && usedStrings.Count > 0)
        {
            throw new InvalidDataException("A cell uses a shared string, but the workbook has no shared-string table.");
        }

        int frozen = 0;
        int frozenForIndirect = 0;
        int frozenForUserFunctions = 0;
        foreach (int sheet in selection.Kept)
        {
            cancellationToken.ThrowIfCancellationRequested();
            OpenXmlSheet worksheet = workbook.Sheets[sheet];
            file.ReportWorksheet(worksheet.Name);
            (int sheetFrozen, int sheetIndirect, int sheetUserFunctions) = RewriteSheet(
                worksheet,
                plans[sheet],
                model,
                stringMap,
                freezeDataTables,
                file.Path,
                cancellationToken);
            frozen += sheetFrozen;
            frozenForIndirect += sheetIndirect;
            frozenForUserFunctions += sheetUserFunctions;
            if (plans[sheet].Limit is { } limit)
            {
                foreach (string relationship in limit.Hyperlinks.ToDelete)
                {
                    worksheet.Part!.DeleteRelationship(relationship);
                }
            }
        }

        foreach (TableRewrite table in tableRewrites.Where(table => table.Removed > 0))
        {
            OpenXmlPartXml.Save(table.Part, table.Document);
        }

        if (sharedStrings is not null)
        {
            CompactSharedStrings(sharedStrings, stringMap, stringReferences, file.Path, cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        List<string> warnings = [];
        XElement root = workbook.Document.Root!;
        if ((string?)root.Element(Main + "calcPr")?.Attribute("calcMode") == "manual")
        {
            warnings.Add(CachedFormulaValue.ManualCalculationWarning);
        }

        (int removedNames, int removedExternalLinks) = RewriteWorkbookPart(workbook, model, selection, usedPivotCaches);
        if (selection.Removed.Count > 0 || frozen > 0 || removedTableFormulas > 0 || removedNames > 0 || removedExternalLinks > 0 || removedCells > 0)
        {
            RequestFullCalculation(workbook);
        }

        OpenXmlPartXml.Save(workbook.WorkbookPart, workbook.Document);

        (bool removedVbaProject, IReadOnlyList<string> vbaWarnings) = ExtractVbaProject.Apply(
            package,
            workbook.WorkbookPart,
            selection.Kept.Select(sheet => workbook.Sheets[sheet].Part!),
            keepVbaProject,
            selection.Removed.Count > 0,
            cancellationToken);
        SheetExtractionEngine.DeleteThumbnail(package);
        DeleteUnreachableParts(package, reachableBefore);
        DropSheetTitles(package);

        if (frozenForIndirect > 0)
        {
            warnings.Add(SheetExtractionEngine.IndirectWarning(frozenForIndirect));
        }

        if (frozenForUserFunctions > 0)
        {
            warnings.Add(SheetExtractionEngine.UserFunctionWarning(frozenForUserFunctions));
        }

        if (hyperlinksToRemovedSheets > 0)
        {
            warnings.Add(SheetExtractionEngine.HyperlinkWarning(hyperlinksToRemovedSheets));
        }

        if (hyperlinksOutsideRanges > 0)
        {
            warnings.Add(SheetExtractionEngine.HyperlinkOutsideRangeWarning(hyperlinksOutsideRanges));
        }

        warnings.AddRange(vbaWarnings);
        return new SheetExtractionEngine.SheetExtractionReport(
            new SheetExtractionChanges(
                Array.AsReadOnly([.. selection.Kept.Select(sheet => workbook.Sheets[sheet].Name)]),
                Array.AsReadOnly([.. selection.Removed.Select(sheet => workbook.Sheets[sheet].Name)]),
                frozen,
                removedNames,
                removedExternalLinks,
                removedTableFormulas,
                removedVbaProject)
            {
                KeptRanges = Array.AsReadOnly([.. selection.Kept
                    .Where(selection.KeptRanges.ContainsKey)
                    .Select(sheet => new SheetRange(workbook.Sheets[sheet].Name, selection.KeptRanges[sheet]))]),
                RemovedCells = removedCells,
            },
            warnings.AsReadOnly(),
            indirectLocations,
            userFunctionLocations);
    }

    private static void RejectUnsupportedParts(Package package, OpenXmlExtractWorkbook workbook)
    {
        PackagePart workbookPart = workbook.WorkbookPart;
        if (package.GetParts().Any(part => UnsupportedContentTypes.Contains(part.ContentType)))
        {
            throw ExtractFailureException.Unsupported(
                "The workbook has slicers or timelines, which refer to tables and pivot caches in a form this tool does not rewrite.");
        }

        if (package.GetParts().Any(part => part.Uri.OriginalString.StartsWith("/xl/model/", StringComparison.OrdinalIgnoreCase)) ||
            workbookPart.GetRelationships().Any(relationship =>
                relationship.RelationshipType.EndsWith("/powerPivotData", StringComparison.OrdinalIgnoreCase)))
        {
            throw ExtractFailureException.DataModel();
        }

        if (workbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.RevisionHeadersRelationship).Any())
        {
            throw ExtractFailureException.Unsupported(
                "The workbook has shared-workbook revision history, which refers to sheets in a form this tool does not rewrite.");
        }

        // A non-worksheet pivot table ([MS-XLSX] CT_PivotTableReference) belongs to the workbook,
        // not to a sheet, so the sheet-rooted scan would not see the cache it uses.
        if (workbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.PivotTableRelationship).Any() ||
            workbook.Document.Root!.Descendants(OpenXmlExtractWorkbook.X15 + "pivotTableReference").Any())
        {
            throw ExtractFailureException.Unsupported(
                "The workbook owns pivot tables outside its sheets, which use pivot caches in a form this tool does not rewrite.");
        }
    }

    // Fails the file on a tainted non-cell location; counts hyperlinks to removed sheets, hyperlinks
    // to deleted cells of kept sheets (those the model without kept ranges, withoutRanges, does not
    // taint), and locations that call INDIRECT or another sheet-dependent function, or a function of
    // a removed VBA project, which stay.
    private static (int HyperlinksToRemovedSheets, int HyperlinksOutsideRanges, int IndirectLocations, int UserFunctionLocations) CheckLocations(
        Package package,
        OpenXmlExtractWorkbook workbook,
        ExtractTaintModel model,
        ExtractTaintModel? withoutRanges,
        SheetSelection selection,
        CancellationToken cancellationToken,
        out IReadOnlySet<Uri> usedPivotCaches)
    {
        FormulaLocationScan scan = OpenXmlFormulaLocations.Scan(package, workbook, model, selection.Kept, cancellationToken);
        int hyperlinks = 0;
        int outsideRanges = 0;
        int indirect = 0;
        int userFunctions = 0;
        foreach (FormulaLocation location in scan.Locations)
        {
            FormulaTaint taint = model.Classify(location.References, location.Sheet, location.Shift);
            if (!taint.Tainted)
            {
                if (taint.CallsIndirect && location.Kind == FormulaLocationKind.Content)
                {
                    indirect++;
                }

                if (taint.CallsUserFunction && location.Kind == FormulaLocationKind.Content)
                {
                    userFunctions++;
                }

                continue;
            }

            if (location.Kind == FormulaLocationKind.Hyperlink)
            {
                if (withoutRanges is not null && !withoutRanges.Classify(location.References, location.Sheet, location.Shift).Tainted)
                {
                    outsideRanges++;
                }
                else
                {
                    hyperlinks++;
                }

                continue;
            }

            throw ExtractFailureException.Unsupported(
                $"Sheet '{workbook.Sheets[location.Sheet].Name}' has a {location.Description} that reads a removed sheet, " +
                $"a cell outside a kept range, another workbook, or a removed defined name, or that this tool cannot read: '{location.Text}'.");
        }

        usedPivotCaches = scan.UsedPivotCaches;
        return (hyperlinks, outsideRanges, indirect, userFunctions);
    }

    private static Dictionary<int, SheetPlan> ReadSheets(
        OpenXmlExtractWorkbook workbook,
        SheetSelection selection,
        ExtractTaintModel model,
        HashSet<int> usedStrings,
        ref long stringReferences,
        CancellationToken cancellationToken)
    {
        Dictionary<int, SheetPlan> plans = [];
        foreach (int sheet in selection.Kept)
        {
            plans.Add(sheet, ReadSheet(workbook.Sheets[sheet], model, usedStrings, ref stringReferences, cancellationToken));
        }

        return plans;
    }

    private static SheetPlan ReadSheet(
        OpenXmlSheet sheet,
        ExtractTaintModel model,
        HashSet<int> usedStrings,
        ref long stringReferences,
        CancellationToken cancellationToken)
    {
        CellArea? range = model.KeptRange(sheet.Position);
        Dictionary<string, FormulaTaint> masters = new(StringComparer.Ordinal);
        Dictionary<string, CellArea?> masterAreas = new(StringComparer.Ordinal);
        HashSet<string> children = new(StringComparer.Ordinal);

        // The extent of each group's kept cells, master included, while any sheet is limited.
        Dictionary<string, CellArea?> sharingCells = new(StringComparer.Ordinal);
        OpenXmlKeptRange.HyperlinkRelationships hyperlinks = new();

        using Stream stream = sheet.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        reader.MoveToContent();
        if (reader.NamespaceURI != Main.NamespaceName || reader.LocalName != "worksheet")
        {
            throw ExtractFailureException.Unsupported(
                $"Sheet '{sheet.Name}' is '{{{reader.NamespaceURI}}}{reader.LocalName}', not a transitional SpreadsheetML worksheet.");
        }

        long cells = 0;
        int removedCells = 0;
        int row = 0;
        CellArea? keptExtent = null;
        bool freezesAny = false;
        bool freezesArrayAnchor = false;
        while (!reader.EOF)
        {
            if (range is not null && IsLimitedContent(reader))
            {
                // Checked now so a file that fails changes nothing; pass 2 applies it again.
                OpenXmlKeptRange.Apply((XElement)XNode.ReadFrom(reader), range, sheet.Name, null, hyperlinks);
                continue;
            }

            if (range is not null && IsRow(reader))
            {
                row = RowNumber(reader, sheet.Name);
            }

            // Fail closed: sheetData may hold only rows, and a row only cells, since anything
            // else would be kept wherever it points.
            if (range is not null && reader.NodeType == XmlNodeType.Element &&
                ((reader.Depth == 2 && !IsRow(reader)) || (reader.Depth == 3 && !IsCell(reader))))
            {
                throw ExtractFailureException.Unsupported(
                    $"Sheet '{sheet.Name}' has '{reader.Name}' among its rows and cells, which this tool cannot place within a kept range.");
            }

            if (!IsCell(reader))
            {
                reader.Read();
                continue;
            }

            if (++cells % 4096 == 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
            }

            XElement cell = (XElement)XNode.ReadFrom(reader);
            XElement? formula = cell.Element(Main + "f");
            if (range is not null)
            {
                (int cellRow, int column) = CellPosition(cell, row, sheet.Name);
                if (!range.Contains(cellRow, column))
                {
                    removedCells++;

                    // A deleted array anchor whose range reaches inside counts as frozen, which
                    // only freezes more spill references.
                    freezesArrayAnchor |= formula is not null && (string?)formula.Attribute("t") == "array" &&
                        !(AreaOf(formula) is { } array && !range.Intersects(array));
                    continue;
                }

                keptExtent = keptExtent?.Union(CellArea.Cell(cellRow, column)) ?? CellArea.Cell(cellRow, column);
            }

            if ((string?)cell.Attribute("t") == "s")
            {
                usedStrings.Add(SharedStringIndex(cell, sheet.Name));
                stringReferences++;
            }

            if (formula is null)
            {
                continue;
            }

            switch ((string?)formula.Attribute("t"))
            {
                case "shared":
                    string group = SharedGroup(formula, cell, sheet.Name);
                    if (formula.Value.Length > 0)
                    {
                        masters[group] = JudgeSharedGroup(formula, cell, sheet, model, range);
                        masterAreas[group] = AreaOf(formula);
                    }
                    else
                    {
                        children.Add(group);
                    }

                    if (model.HasLimitedSheets)
                    {
                        // An unplaced cell is recorded as null, which no group range covers.
                        sharingCells[group] = CellArea.TryParse((string?)cell.Attribute("r"), out CellArea? position) && sharingCells.GetValueOrDefault(group, position) is { } extent
                            ? extent.Union(position)
                            : null;
                    }

                    break;

                // Frozen when anything else is, decided in pass 2; here only a range crossing it.
                case "dataTable":
                    freezesAny |= range is not null && !OpenXmlKeptRange.DataTableInside(formula, range);
                    break;

                // Only whether anything freezes, and whether an array anchor does, is needed here;
                // pass 2 judges each cell again.
                default:
                    bool freezes = Judge(formula, sheet, model, range).Freezes;
                    freezesAny |= freezes;
                    freezesArrayAnchor |= freezes && (string?)formula.Attribute("t") == "array";
                    break;
            }
        }

        Dictionary<string, FormulaTaint> frozenGroups = new(StringComparer.Ordinal);
        foreach ((string group, FormulaTaint taint) in masters)
        {
            // The group is judged by its range's hull, so a cell sharing it from outside that
            // range would read past the hull. Excel never writes one; a hand-made file may. It
            // matters only for kept ranges, so without one nothing changes.
            bool sharerOutside = sharingCells.TryGetValue(group, out CellArea? extent) &&
                !(extent is not null && masterAreas[group] is { } area && area.Contains(extent));
            if (taint.Freezes || sharerOutside)
            {
                frozenGroups.Add(group, sharerOutside ? taint.Or(new FormulaTaint(Tainted: true, CallsIndirect: false)) : taint);
            }
        }

        // A kept cell that shares a formula nobody defines, or whose definition lies outside the
        // kept range, cannot be read, so it is frozen.
        foreach (string group in children.Where(group => !masters.ContainsKey(group)))
        {
            frozenGroups.Add(group, new FormulaTaint(Tainted: true, CallsIndirect: false));
        }

        return new SheetPlan(
            frozenGroups,
            freezesAny || frozenGroups.Count > 0,
            freezesArrayAnchor,
            range is null ? null : new LimitedSheetPlan(range, keptExtent, removedCells, hyperlinks));
    }

    // A shared group is judged by its defining formula shifted over the group's range. On a
    // limited sheet a group whose range is not fully inside freezes, since its definition or
    // some of its cells go. A range or defining cell that cannot be read leaves the shift unknown.
    private static FormulaTaint JudgeSharedGroup(XElement formula, XElement cell, OpenXmlSheet sheet, ExtractTaintModel model, CellArea? range)
    {
        CellArea? group = AreaOf(formula);
        if (range is not null && (group is null || !range.Contains(group)))
        {
            return new FormulaTaint(Tainted: true, CallsIndirect: false);
        }

        ReferenceShift? shift = group is not null && CellArea.TryParse((string?)cell.Attribute("r"), out CellArea? anchor)
            ? ReferenceShift.Over(group, anchor.FirstRow, anchor.FirstColumn)
            : null;
        return model.Classify(OpenXmlFormulaScanner.Scan(formula.Value), sheet.Position, shift);
    }

    // A formula that is not shared. On a limited sheet an array formula freezes when its range is
    // not fully inside.
    private static FormulaTaint Judge(XElement formula, OpenXmlSheet sheet, ExtractTaintModel model, CellArea? range)
    {
        FormulaTaint taint = model.Classify(OpenXmlFormulaScanner.Scan(formula.Value), sheet.Position);
        bool arrayCrosses = range is not null && (string?)formula.Attribute("t") == "array" &&
            !(AreaOf(formula) is { } array && range.Contains(array));
        return arrayCrosses ? taint.Or(new FormulaTaint(Tainted: true, CallsIndirect: false)) : taint;
    }

    // The range a shared, array, or data-table formula covers, from its ref attribute.
    private static CellArea? AreaOf(XElement formula) =>
        CellArea.TryParse((string?)formula.Attribute("ref"), out CellArea? area) ? area : null;

    // A top-level worksheet child other than sheetData, which a limited sheet reads whole.
    private static bool IsLimitedContent(XmlReader reader) =>
        reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
        !(reader.LocalName == "sheetData" && reader.NamespaceURI == Main.NamespaceName);

    private static bool IsRow(XmlReader reader) =>
        reader.NodeType == XmlNodeType.Element &&
        reader.LocalName == "row" &&
        reader.NamespaceURI == Main.NamespaceName;

    // A limited sheet places rows and cells by their references, which Excel always writes; one
    // left implicit fails rather than be guessed.
    private static int RowNumber(XmlReader reader, string sheetName) =>
        int.TryParse(reader.GetAttribute("r"), NumberStyles.None, CultureInfo.InvariantCulture, out int row) && row is >= 1 and <= CellArea.MaximumRow
            ? row
            : throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has a row without a readable number, so it cannot be limited to a range.");

    private static (int Row, int Column) CellPosition(XElement cell, int row, string sheetName)
    {
        if (!CellArea.TryParse((string?)cell.Attribute("r"), out CellArea? position) || position.FirstRow != position.LastRow ||
            position.FirstColumn != position.LastColumn)
        {
            throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has a cell without a readable reference, so it cannot be limited to a range.");
        }

        return position.FirstRow == row
            ? (position.FirstRow, position.FirstColumn)
            : throw new InvalidDataException($"Worksheet '{sheetName}', cell '{(string?)cell.Attribute("r")}' is not in row {row}, which holds it.");
    }

    private static (int Frozen, int Indirect, int UserFunctions) RewriteSheet(
        OpenXmlSheet sheet,
        SheetPlan plan,
        ExtractTaintModel model,
        Dictionary<int, int> stringMap,
        bool freezeDataTables,
        string workbookPath,
        CancellationToken cancellationToken)
    {
        int frozen = 0;
        int indirect = 0;
        int userFunctions = 0;
        LimitedSheetPlan? limit = plan.Limit;
        OpenXmlPartXml.Rewrite(sheet.Part!, workbookPath, (reader, writer) =>
        {
            long nodes = 0;
            int row = 0;
            bool hasNode = true;
            while (hasNode)
            {
                if (++nodes % 4096 == 0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                }

                if (limit is not null && IsLimitedContent(reader))
                {
                    XElement? content = OpenXmlKeptRange.Apply(
                        (XElement)XNode.ReadFrom(reader),
                        limit.Range,
                        sheet.Name,
                        limit.KeptExtent,
                        new OpenXmlKeptRange.HyperlinkRelationships());
                    content?.WriteTo(writer);
                    hasNode = !reader.EOF;
                    continue;
                }

                if (limit is not null && IsRow(reader))
                {
                    row = RowNumber(reader, sheet.Name);
                    if (row < limit.Range.FirstRow || row > limit.Range.LastRow)
                    {
                        // The row goes with its cells, height, visibility, and style.
                        reader.Skip();
                        hasNode = !reader.EOF;
                        continue;
                    }

                    CopyRowStart(reader, writer, limit.Range);
                    hasNode = reader.Read();
                    continue;
                }

                if (!IsCell(reader))
                {
                    OpenXmlPartXml.CopyNode(reader, writer);
                    hasNode = reader.Read();
                    continue;
                }

                XElement cell = (XElement)XNode.ReadFrom(reader);
                if (limit is not null)
                {
                    (int cellRow, int column) = CellPosition(cell, row, sheet.Name);
                    if (!limit.Range.Contains(cellRow, column))
                    {
                        hasNode = !reader.EOF;
                        continue;
                    }
                }

                if (cell.Element(Main + "f") is { } formula)
                {
                    FormulaTaint taint = (string?)formula.Attribute("t") switch
                    {
                        "shared" => plan.FrozenSharedGroups.GetValueOrDefault(SharedGroup(formula, cell, sheet.Name)),
                        "dataTable" => new FormulaTaint(
                            Tainted: freezeDataTables || (limit is not null && !OpenXmlKeptRange.DataTableInside(formula, limit.Range)),
                            CallsIndirect: false),
                        _ => Judge(formula, sheet, model, limit?.Range),
                    };

                    if (taint.Freezes)
                    {
                        if (!CachedFormulaValue.IsPresent(cell.Element(Main + "v")?.Value, (string?)cell.Attribute("t") == "str"))
                        {
                            throw CachedFormulaValue.Missing(sheet.Name, (string?)cell.Attribute("r") ?? "without a reference");
                        }

                        formula.Remove();
                        frozen++;
                        if (taint.CallsIndirect)
                        {
                            indirect++;
                        }

                        if (taint.CallsUserFunction)
                        {
                            userFunctions++;
                        }
                    }
                }

                if ((string?)cell.Attribute("t") == "s")
                {
                    int index = SharedStringIndex(cell, sheet.Name);
                    cell.Element(Main + "v")!.Value = stringMap[index].ToString(CultureInfo.InvariantCulture);
                }

                cell.WriteTo(writer);

                // Reading the cell left the reader on the node after it.
                hasNode = !reader.EOF;
            }
        }, cancellationToken);

        return (frozen, indirect, userFunctions);
    }

    // Copies a kept row's start tag, without a spans hint that reaches outside the kept columns.
    private static void CopyRowStart(XmlReader reader, XmlWriter writer, CellArea range)
    {
        bool empty = reader.IsEmptyElement;
        writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
        if (reader.MoveToFirstAttribute())
        {
            do
            {
                if (!(reader.NamespaceURI.Length == 0 && reader.LocalName == "spans" && !OpenXmlKeptRange.SpansHold(reader.Value, range)))
                {
                    writer.WriteAttributeString(reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value);
                }
            }
            while (reader.MoveToNextAttribute());

            reader.MoveToElement();
        }

        if (empty)
        {
            writer.WriteEndElement();
        }
    }

    // Removes tainted formula definitions from the loaded table; the caller saves it.
    private static TableRewrite PlanTable(OpenXmlTable table, ExtractTaintModel model)
    {
        XDocument document = OpenXmlPartXml.Load(table.Part);
        int removed = 0;
        foreach (XElement column in document.Root!.Descendants(Main + "tableColumn"))
        {
            foreach (XElement definition in column.Elements()
                .Where(element => element.Name == Main + "calculatedColumnFormula" || element.Name == Main + "totalsRowFormula")
                .ToArray())
            {
                // The totals-row function stays: Excel refuses a table whose totals cell holds a
                // value while its column has no totals function, as values found.
                // Which cell a definition is written for is not recorded, so a relative reference
                // to a limited sheet taints it.
                if (model.Classify(OpenXmlFormulaScanner.Scan(definition.Value), table.Sheet, shift: null).Freezes)
                {
                    OpenXmlPartXml.RemoveWithLeadingWhitespace(definition);
                    removed++;
                }
            }
        }

        return new TableRewrite(table.Part, document, removed);
    }

    private static void CompactSharedStrings(
        PackagePart part,
        Dictionary<int, int> stringMap,
        long stringReferences,
        string workbookPath,
        CancellationToken cancellationToken)
    {
        int entries = 0;
        OpenXmlPartXml.Rewrite(part, workbookPath, (reader, writer) =>
        {
            bool hasNode = true;
            while (hasNode)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.Depth == 0)
                {
                    bool empty = reader.IsEmptyElement;
                    writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    if (reader.MoveToFirstAttribute())
                    {
                        do
                        {
                            string value = reader.NamespaceURI.Length == 0
                                ? reader.LocalName switch
                                {
                                    "count" => stringReferences.ToString(CultureInfo.InvariantCulture),
                                    "uniqueCount" => stringMap.Count.ToString(CultureInfo.InvariantCulture),
                                    _ => reader.Value,
                                }
                                : reader.Value;
                            writer.WriteAttributeString(reader.Prefix, reader.LocalName, reader.NamespaceURI, value);
                        }
                        while (reader.MoveToNextAttribute());

                        reader.MoveToElement();
                    }

                    if (empty)
                    {
                        writer.WriteEndElement();
                    }

                    hasNode = reader.Read();
                    continue;
                }

                if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
                    reader.NamespaceURI == Main.NamespaceName && reader.LocalName == "si")
                {
                    if (stringMap.ContainsKey(entries++))
                    {
                        writer.WriteNode(reader, defattr: false);
                    }
                    else
                    {
                        reader.Skip();
                    }

                    // Both leave the reader on the node after the entry.
                    hasNode = !reader.EOF;
                    continue;
                }

                // Indentation between entries is dropped rather than left where entries went.
                if (reader.NodeType == XmlNodeType.Whitespace && reader.Depth == 1)
                {
                    hasNode = reader.Read();
                    continue;
                }

                OpenXmlPartXml.CopyNode(reader, writer);
                hasNode = reader.Read();
            }
        }, cancellationToken);

        if (stringMap.Count > 0 && stringMap.Keys.Max() >= entries)
        {
            throw new InvalidDataException(
                $"A cell uses shared string {stringMap.Keys.Max()}, but the workbook has only {entries}.");
        }
    }

    // Returns the deleted defined names and external links.
    private static (int RemovedNames, int RemovedExternalLinks) RewriteWorkbookPart(
        OpenXmlExtractWorkbook workbook,
        ExtractTaintModel model,
        SheetSelection selection,
        IReadOnlySet<Uri> usedPivotCaches)
    {
        PackagePart workbookPart = workbook.WorkbookPart;
        XElement root = workbook.Document.Root!;

        int[] newPosition = Enumerable.Repeat(-1, workbook.Sheets.Count).ToArray();
        for (int index = 0; index < selection.Kept.Count; index++)
        {
            newPosition[selection.Kept[index]] = index;
        }

        foreach (int removed in selection.Removed)
        {
            OpenXmlSheet sheet = workbook.Sheets[removed];
            OpenXmlPartXml.RemoveWithLeadingWhitespace(sheet.Element);
            workbookPart.DeleteRelationship(sheet.RelationshipId);
        }

        int removedNames = 0;
        for (int index = 0; index < workbook.Names.Count; index++)
        {
            OpenXmlDefinedName name = workbook.Names[index];
            if (model.IsNameTainted(index))
            {
                OpenXmlPartXml.RemoveWithLeadingWhitespace(name.Element);
                removedNames++;
            }
            else if (name.Info.LocalSheet is { } local)
            {
                name.Element.SetAttributeValue("localSheetId", newPosition[local].ToString(CultureInfo.InvariantCulture));
            }
        }

        if (root.Element(Main + "definedNames") is { } definedNames && !definedNames.HasElements)
        {
            OpenXmlPartXml.RemoveWithLeadingWhitespace(definedNames);
        }

        // Web-publish entries name sheets and ranges of sheets that may be removed. webPublishing
        // holds only page settings, so it stays.
        if (root.Element(Main + "webPublishObjects") is { } webPublishObjects)
        {
            OpenXmlPartXml.RemoveWithLeadingWhitespace(webPublishObjects);
        }

        int removedExternalLinks = 0;
        if (root.Element(Main + "externalReferences") is { } externalReferences)
        {
            removedExternalLinks = externalReferences.Elements(Main + "externalReference").Count();
            OpenXmlPartXml.RemoveWithLeadingWhitespace(externalReferences);
        }

        foreach (PackageRelationship link in workbookPart
            .GetRelationshipsByType(OpenXmlExtractWorkbook.ExternalLinkRelationship)
            .ToArray())
        {
            workbookPart.DeleteRelationship(link.Id);
        }

        RemoveUnusedPivotCaches(workbookPart, root, usedPivotCaches);
        PointViewsAtKeptSheets(workbook, selection, newPosition);
        return (removedNames, removedExternalLinks);
    }

    // Only a cache whose source is a range, table, or name of this workbook goes; see
    // OpenXmlFormulaLocations.HasWorkbookSource.
    private static void RemoveUnusedPivotCaches(PackagePart workbookPart, XElement root, IReadOnlySet<Uri> usedPivotCaches)
    {
        XName relationshipId = OpenXmlExtractWorkbook.Relationships + "id";
        foreach (XElement cache in root.Descendants()
            .Where(element => element.Name.LocalName == "pivotCache" && element.Attribute(relationshipId) is not null)
            .ToArray())
        {
            string id = (string)cache.Attribute(relationshipId)!;
            if (!workbookPart.RelationshipExists(id))
            {
                throw new InvalidDataException($"Pivot cache relationship '{id}' does not exist.");
            }

            PackageRelationship relationship = workbookPart.GetRelationship(id);
            Uri target = PackUriHelper.ResolvePartUri(workbookPart.Uri, relationship.TargetUri);
            if (usedPivotCaches.Contains(target) ||
                !workbookPart.Package.PartExists(target) ||
                !OpenXmlFormulaLocations.HasWorkbookSource(workbookPart.Package.GetPart(target)))
            {
                continue;
            }

            // An emptied list goes too, up to an empty extension list: the schema requires entries.
            XElement? parent = cache.Parent;
            OpenXmlPartXml.RemoveWithLeadingWhitespace(cache);
            workbookPart.DeleteRelationship(id);
            while (parent is not null && parent != root && !parent.HasElements)
            {
                XElement? next = parent.Parent;
                OpenXmlPartXml.RemoveWithLeadingWhitespace(parent);
                parent = next;
            }
        }
    }

    private static void PointViewsAtKeptSheets(OpenXmlExtractWorkbook workbook, SheetSelection selection, int[] newPosition)
    {
        XElement root = workbook.Document.Root!;
        int firstVisible = selection.Kept.First(sheet => workbook.Sheets[sheet].Visible);

        int Target(int? oldPosition) =>
            oldPosition is int position && position < newPosition.Length && newPosition[position] >= 0 && workbook.Sheets[position].Visible
                ? newPosition[position]
                : newPosition[firstVisible];

        foreach (XElement view in root.Element(Main + "bookViews")?.Elements(Main + "workbookView") ?? [])
        {
            foreach (string attribute in new[] { "activeTab", "firstSheet" })
            {
                int target = Target(ParsePosition((string?)view.Attribute(attribute)) ?? 0);
                if (view.Attribute(attribute) is not null || target != 0)
                {
                    view.SetAttributeValue(attribute, target.ToString(CultureInfo.InvariantCulture));
                }
            }
        }

        HashSet<string> removedIds = new(
            selection.Removed.Select(sheet => (string?)workbook.Sheets[sheet].Element.Attribute("sheetId") ?? string.Empty),
            StringComparer.Ordinal);
        string? firstVisibleId = (string?)workbook.Sheets[firstVisible].Element.Attribute("sheetId");
        foreach (XElement view in root.Element(Main + "customWorkbookViews")?.Elements(Main + "customWorkbookView") ?? [])
        {
            if ((string?)view.Attribute("activeSheetId") is { } active && removedIds.Contains(active) && firstVisibleId is not null)
            {
                view.SetAttributeValue("activeSheetId", firstVisibleId);
            }
        }
    }

    // As values does: the calculation chain lists removed cells, and full calculation on load
    // replaces the frozen and removed results' dependents.
    private static void RequestFullCalculation(OpenXmlExtractWorkbook workbook)
    {
        PackagePart workbookPart = workbook.WorkbookPart;
        foreach (string type in new[]
        {
            OpenXmlExtractWorkbook.CalculationChainRelationship,
            OpenXmlExtractWorkbook.VolatileDependenciesRelationship,
        })
        {
            foreach (PackageRelationship relationship in workbookPart.GetRelationshipsByType(type).ToArray())
            {
                workbookPart.DeleteRelationship(relationship.Id);
            }
        }

        XElement root = workbook.Document.Root!;
        XElement? calculation = root.Element(Main + "calcPr");
        if (calculation is null)
        {
            calculation = new XElement(Main + "calcPr");
            XElement anchor = CalculationAnchors
                .Select(name => root.Element(Main + name))
                .First(element => element is not null)!;
            anchor.AddAfterSelf(calculation);
        }

        calculation.SetAttributeValue("calcId", "0");
        calculation.SetAttributeValue("calcCompleted", "0");
        calculation.SetAttributeValue("forceFullCalc", "1");
        calculation.SetAttributeValue("fullCalcOnLoad", "1");
    }

    // Deletes what only the removed sheets, links, caches, the calculation chain, and a removed VBA
    // project reached.
    // Parts no relationship reached in the source are not this tool's to delete.
    internal static void DeleteUnreachableParts(Package package, HashSet<Uri> reachableBefore)
    {
        HashSet<Uri> reachableAfter = OpenXmlExtractWorkbook.ReachableParts(package);
        foreach (Uri part in reachableBefore.Where(part => !reachableAfter.Contains(part)).ToArray())
        {
            package.DeletePart(part);
        }
    }

    internal static void DropSheetTitles(Package package)
    {
        PackageRelationship? relationship = package
            .GetRelationshipsByType(OpenXmlExtractWorkbook.ExtendedPropertiesRelationship)
            .FirstOrDefault(candidate => candidate.TargetMode == TargetMode.Internal);
        if (relationship is null)
        {
            return;
        }

        Uri uri = PackUriHelper.ResolvePartUri(new Uri("/", UriKind.Relative), relationship.TargetUri);
        if (!package.PartExists(uri))
        {
            return;
        }

        PackagePart part = package.GetPart(uri);
        XDocument document = OpenXmlPartXml.Load(part);
        XNamespace properties = ExtendedPropertiesNamespace;
        XElement[] titles = [.. document.Root?.Elements()
            .Where(element => element.Name == properties + "HeadingPairs" || element.Name == properties + "TitlesOfParts") ?? []];
        if (titles.Length == 0)
        {
            return;
        }

        foreach (XElement element in titles)
        {
            OpenXmlPartXml.RemoveWithLeadingWhitespace(element);
        }

        OpenXmlPartXml.Save(part, document);
    }

    private static bool IsCell(XmlReader reader) =>
        reader.NodeType == XmlNodeType.Element &&
        reader.LocalName == "c" &&
        reader.NamespaceURI == Main.NamespaceName;

    private static int SharedStringIndex(XElement cell, string sheetName)
    {
        string? value = cell.Element(Main + "v")?.Value;
        return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index)
            ? index
            : throw new InvalidDataException(
                $"Worksheet '{sheetName}', cell '{(string?)cell.Attribute("r")}' has the invalid shared-string index '{value}'.");
    }

    private static string SharedGroup(XElement formula, XElement cell, string sheetName) =>
        (string?)formula.Attribute("si") ??
        throw new InvalidDataException(
            $"Worksheet '{sheetName}', cell '{(string?)cell.Attribute("r")}' shares a formula without a group index.");

    private static int? ParsePosition(string? value) =>
        int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int position) ? position : null;

    /// <summary>What pass 1 learned about one kept worksheet.</summary>
    /// <param name="FrozenSharedGroups">Shared-formula groups whose every kept cell is frozen, by group index.</param>
    /// <param name="FreezesAny">Whether any cell formula is frozen, other than a data table frozen because another formula is.</param>
    /// <param name="FreezesArrayAnchor">Whether an array or dynamic-array formula is frozen.</param>
    /// <param name="Limit">What pass 2 needs to limit the sheet to its kept range; null for a sheet that is not limited.</param>
    private sealed record SheetPlan(
        IReadOnlyDictionary<string, FormulaTaint> FrozenSharedGroups,
        bool FreezesAny,
        bool FreezesArrayAnchor,
        LimitedSheetPlan? Limit);

    /// <summary>What pass 1 learned about a limited sheet.</summary>
    /// <param name="Range">The kept range.</param>
    /// <param name="KeptExtent">The extent of the cells inside the range, the new dimension; null when none.</param>
    /// <param name="RemovedCells">The cells outside the range, which pass 2 deletes.</param>
    /// <param name="Hyperlinks">The relationships of the hyperlinks kept and dropped.</param>
    private sealed record LimitedSheetPlan(
        CellArea Range,
        CellArea? KeptExtent,
        int RemovedCells,
        OpenXmlKeptRange.HyperlinkRelationships Hyperlinks);

    /// <summary>A kept table part, loaded, with its tainted formula definitions already removed.</summary>
    private sealed record TableRewrite(PackagePart Part, XDocument Document, int Removed);
}
