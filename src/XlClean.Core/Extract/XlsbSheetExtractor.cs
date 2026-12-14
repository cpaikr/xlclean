namespace XlClean.Core.Extract;

using System.Buffers.Binary;
using System.IO.Packaging;

/// <summary>
/// Removes every sheet but the kept ones from a staged .xlsb copy and freezes what the kept sheets
/// read from the rest.
/// </summary>
/// <remarks>
/// <para>
/// The rules are those of <see cref="OpenXmlSheetExtractor"/>; plans/extract.md has the .xlsb
/// specifics. Kept worksheets are streamed twice: pass 1 checks every record type against
/// <see cref="XlsbExtractRecords"/>, judges shared and array ranges, and collects the shared
/// strings and non-cell formulas in use; pass 2 writes frozen cells as value records, drops frozen
/// range definitions (and data tables when anything froze), renumbers defined names in kept
/// formulas, and remaps shared strings. A sheet part pass 2 would write unchanged is left as it
/// is, binary index included.
/// </para>
/// <para>
/// A shared or array range belongs to the formula cell its record directly follows, which need
/// not be the first cell of its range ([MS-XLSB] 2.5.98.40 PtgExp). A PtgExp cell whose anchor
/// has no such range, or whose range does not cover it, cannot be read and is frozen; a range is
/// written only with its anchor cell kept as a formula.
/// </para>
/// <para>
/// Sheet references stay valid without touching any formula: BrtExternSheet is rewritten in place
/// with the same entries in the same order, so every ixti keeps its meaning, while each entry's
/// sheet positions follow the kept sheets. Defined names are deleted, so PtgName and PtgNameX
/// indices in kept formulas are renumbered in place; the index is always four bytes.
/// </para>
/// <para>
/// Every kept sheet, table, and non-cell location is read and judged before the first part
/// changes, so no decision depends on a part already rewritten. When an array formula freezes,
/// the sheets are read again with every use of the spill operator tainted, as in .xlsx. Some
/// malformed structures, such as a shared-string index past the table or an Xti that names no
/// sheet, surface only while writing; the file then fails and its staged copy is discarded.
/// </para>
/// </remarks>
internal static class XlsbSheetExtractor
{
    public const string BinaryIndexRelationship = "http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex";

    private const int BufferSize = 1024 * 1024;

    private static readonly FormulaTaint Unreadable = new(Tainted: true, CallsIndirect: false);

    public static SheetExtractionEngine.SheetExtractionReport Transform(
        WorkbookFile file,
        IReadOnlyList<string> sheetNames,
        IReadOnlyDictionary<string, CellArea> keptRanges,
        bool keepVbaProject,
        CancellationToken cancellationToken)
    {
        using Package package = Package.Open(file.Path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        HashSet<Uri> reachableBefore = OpenXmlExtractWorkbook.ReachableParts(package);
        XlsbExtractWorkbook workbook = XlsbExtractWorkbook.Read(package, cancellationToken);
        RejectUnsupportedParts(package, workbook.WorkbookPart);

        SheetSelection selection = SheetSelection.Choose([.. workbook.Sheets.Select(sheet => sheet.Info)], sheetNames, keptRanges);
        HashSet<int> kept = [.. selection.Kept];

        // Without the project, a call to a function it may define shows #NAME? after recalculation.
        bool userFunctionsRemoved = !keepVbaProject && ExtractVbaProject.ProjectRelationships(workbook.WorkbookPart).Any();
        ExtractTaintModel model = workbook.CreateModel(selection.Removed, userFunctionsRemoved: userFunctionsRemoved, keptRanges: selection.KeptRanges);
        List<FormulaLocation> locations = [];
        HashSet<uint> usedStrings = [];
        long stringReferences = 0;
        Dictionary<int, SheetPlan> plans = ReadSheets(workbook, selection, model, locations, usedStrings, ref stringReferences, cancellationToken);

        // A frozen dynamic-array anchor no longer spills, so every spill reference freezes too.
        if (plans.Values.Any(plan => plan.FreezesArrayAnchor))
        {
            model = workbook.CreateModel(selection.Removed, spillAnchorsFrozen: true, userFunctionsRemoved, selection.KeptRanges);
            locations.Clear();
            usedStrings.Clear();
            stringReferences = 0;
            plans = ReadSheets(workbook, selection, model, locations, usedStrings, ref stringReferences, cancellationToken);
        }

        foreach ((int sheet, CellArea range) in selection.KeptRanges)
        {
            XlsbKeptRange.CheckParts(workbook.Sheets[sheet].Part!, range, workbook.Sheets[sheet].Name, cancellationToken);
        }

        NameRenumbering names = new(workbook, model);

        XlsbTable[] keptTables = [.. workbook.Tables.Where(table => kept.Contains(table.Sheet))];
        int frozenTableFormulas = 0;
        foreach (XlsbTable table in keptTables)
        {
            frozenTableFormulas += ReadTable(workbook, table, model, cancellationToken);
        }

        HashSet<uint> keptPivotCaches = ScanPivotTables(workbook, model, selection.Kept, locations, cancellationToken);
        keptPivotCaches.UnionWith(CachesWithoutWorkbookSource(workbook, cancellationToken));
        locations.AddRange(OpenXmlFormulaLocations
            .Scan(package, selection.Kept.Select(sheet => (sheet, workbook.Sheets[sheet].Part!)), model, cancellationToken)
            .Locations);
        ExtractTaintModel? withoutRanges = selection.KeptRanges.Count > 0
            ? workbook.CreateModel(selection.Removed, model.SpillAnchorsFrozen, userFunctionsRemoved)
            : null;
        (int hyperlinksToRemovedSheets, int hyperlinksOutsideRanges, int indirectLocations, int userFunctionLocations) =
            CheckLocations(workbook, model, withoutRanges, locations);

        // A what-if data table recalculates from cells that may now be frozen. Deleted cells alone
        // freeze none, as in .xlsx; a data table that reaches outside a kept range freezes all.
        bool anyFrozen = frozenTableFormulas > 0 || plans.Values.Any(plan => plan.FrozenCells > 0 || plan.FreezesDataTables);
        int removedCells = plans.Values.Sum(plan => plan.RemovedCells);

        PackagePart? sharedStrings = XlsbPackage
            .GetRelatedParts(workbook.WorkbookPart, OpenXmlExtractWorkbook.SharedStringsRelationship)
            .SingleOrDefault();
        if (sharedStrings is null && usedStrings.Count > 0)
        {
            throw new InvalidDataException("A cell uses a shared string, but the workbook has no shared-string table.");
        }

        Dictionary<uint, uint> stringMap = usedStrings.Order()
            .Select((oldIndex, newIndex) => (oldIndex, newIndex))
            .ToDictionary(pair => pair.oldIndex, pair => (uint)pair.newIndex);

        int frozen = 0;
        int frozenForIndirect = 0;
        int frozenForUserFunctions = 0;
        foreach (int sheet in selection.Kept)
        {
            cancellationToken.ThrowIfCancellationRequested();
            XlsbSheet worksheet = workbook.Sheets[sheet];
            file.ReportWorksheet(worksheet.Name);
            (int sheetFrozen, int sheetIndirect, int sheetUserFunctions, bool changed) = RewriteSheet(
                workbook, worksheet, plans[sheet], selection.KeptRanges.GetValueOrDefault(sheet), model, names, stringMap, anyFrozen, file.Path, cancellationToken);
            frozen += sheetFrozen;
            frozenForIndirect += sheetIndirect;
            frozenForUserFunctions += sheetUserFunctions;

            // The binary index holds offsets into the sheet stream; it stays valid only when the
            // stream is byte-identical.
            if (changed)
            {
                foreach (PackageRelationship index in worksheet.Part!.GetRelationshipsByType(BinaryIndexRelationship).ToArray())
                {
                    worksheet.Part.DeleteRelationship(index.Id);
                }
            }
        }

        foreach (XlsbTable table in keptTables)
        {
            RewriteTable(workbook, table, model, names, file.Path, cancellationToken);
        }

        if (sharedStrings is not null)
        {
            CompactSharedStrings(sharedStrings, stringMap, stringReferences, file.Path, cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        List<string> warnings = [];
        if (workbook.Records.FirstOrDefault(record => record.Type == XlsbExtractRecords.CalcProp) is { Data: not null } calculation &&
            XlsbFormulaCells.IsManualCalculation(calculation))
        {
            warnings.Add(CachedFormulaValue.ManualCalculationWarning);
        }

        bool requestFullCalculation = selection.Removed.Count > 0 || frozen > 0 || frozenTableFormulas > 0 || removedCells > 0 ||
            workbook.Names.Where((_, index) => model.IsNameTainted(index)).Any() ||
            workbook.SupportingLinks.Any(link => link.Kind == XlsbSupportingLinkKind.ExternalWorkbook);
        (int removedNames, int removedExternalLinks) = RewriteWorkbookPart(
            workbook, model, selection, names, keptPivotCaches, requestFullCalculation, cancellationToken);
        if (requestFullCalculation)
        {
            foreach (string type in new[]
            {
                OpenXmlExtractWorkbook.CalculationChainRelationship,
                OpenXmlExtractWorkbook.VolatileDependenciesRelationship,
            })
            {
                foreach (PackageRelationship relationship in workbook.WorkbookPart.GetRelationshipsByType(type).ToArray())
                {
                    workbook.WorkbookPart.DeleteRelationship(relationship.Id);
                }
            }
        }

        (bool removedVbaProject, IReadOnlyList<string> vbaWarnings) = ExtractVbaProject.Apply(
            package,
            workbook.WorkbookPart,
            selection.Kept.Select(sheet => workbook.Sheets[sheet].Part!),
            keepVbaProject,
            selection.Removed.Count > 0,
            cancellationToken);
        SheetExtractionEngine.DeleteThumbnail(package);
        OpenXmlSheetExtractor.DeleteUnreachableParts(package, reachableBefore);
        OpenXmlSheetExtractor.DropSheetTitles(package);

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
                frozenTableFormulas,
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

    /// <summary>
    /// Fails on parts that refer to sheets, tables, or caches in a form this tool does not
    /// rewrite: slicers, timelines, a Power Pivot data model, and shared-workbook revisions.
    /// </summary>
    internal static void RejectUnsupportedParts(Package package, PackagePart workbookPart)
    {
        foreach (PackagePart part in package.GetParts())
        {
            if (part.ContentType.Contains("slicer", StringComparison.OrdinalIgnoreCase) ||
                part.ContentType.Contains("timeline", StringComparison.OrdinalIgnoreCase))
            {
                throw ExtractFailureException.Unsupported(
                    "The workbook has slicers or timelines, which refer to tables and pivot caches in a form this tool does not rewrite.");
            }

            if (part.Uri.OriginalString.StartsWith("/xl/model/", StringComparison.OrdinalIgnoreCase))
            {
                throw ExtractFailureException.DataModel();
            }
        }

        if (workbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.RevisionHeadersRelationship).Any())
        {
            throw ExtractFailureException.Unsupported(
                "The workbook has shared-workbook revision history, which refers to sheets in a form this tool does not rewrite.");
        }
    }

    /// <summary>The column of the anchor a lone PtgExp points at: PtgExtraCol (2.5.98.42) in rgcb.</summary>
    internal static uint SharedColumn(Biff12Record record, XlsbFormulaSpan span)
    {
        if (span.ExtraLength < sizeof(uint))
        {
            throw new InvalidDataException($"Binary workbook record {record.Type} shares a formula without its column.");
        }

        return BinaryPrimitives.ReadUInt32LittleEndian(span.Extra(record));
    }

    // Fails the file on a tainted non-cell location; counts hyperlinks to removed sheets, hyperlinks
    // to deleted cells of kept sheets (those the model without kept ranges, withoutRanges, does not
    // taint), and locations that call INDIRECT or another sheet-dependent function, or a function of
    // a removed VBA project.
    private static (int HyperlinksToRemovedSheets, int HyperlinksOutsideRanges, int IndirectLocations, int UserFunctionLocations) CheckLocations(
        XlsbExtractWorkbook workbook,
        ExtractTaintModel model,
        ExtractTaintModel? withoutRanges,
        List<FormulaLocation> locations)
    {
        int hyperlinks = 0;
        int outsideRanges = 0;
        int indirect = 0;
        int userFunctions = 0;
        foreach (FormulaLocation location in locations)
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

        return (hyperlinks, outsideRanges, indirect, userFunctions);
    }

    private static Dictionary<int, SheetPlan> ReadSheets(
        XlsbExtractWorkbook workbook,
        SheetSelection selection,
        ExtractTaintModel model,
        List<FormulaLocation> locations,
        HashSet<uint> usedStrings,
        ref long stringReferences,
        CancellationToken cancellationToken)
    {
        Dictionary<int, SheetPlan> plans = [];
        foreach (int sheet in selection.Kept)
        {
            plans.Add(sheet, ReadSheet(
                workbook,
                workbook.Sheets[sheet],
                selection.KeptRanges.GetValueOrDefault(sheet),
                model,
                locations,
                usedStrings,
                ref stringReferences,
                cancellationToken));
        }

        return plans;
    }

    // The ids of pivot caches that stay even when no kept pivot table uses them: every cache whose
    // source is not a range, table, or name of this workbook (XlsbPivotTables.HasWorkbookSource).
    private static IEnumerable<uint> CachesWithoutWorkbookSource(XlsbExtractWorkbook workbook, CancellationToken cancellationToken)
    {
        PackagePart workbookPart = workbook.WorkbookPart;
        foreach (Biff12Record record in workbook.Records.Where(record => record.Type == XlsbExtractRecords.BeginPivotCacheId))
        {
            // BrtBeginPivotCacheID (2.4.169): idSx (4), RelID.
            uint id = record.ReadUInt32(0);
            if (record.ReadWideString(4, out _) is not { } relationshipId ||
                !workbookPart.RelationshipExists(relationshipId) ||
                workbookPart.GetRelationship(relationshipId) is not { TargetMode: TargetMode.Internal } relationship)
            {
                yield return id;
                continue;
            }

            Uri target = PackUriHelper.ResolvePartUri(workbookPart.Uri, relationship.TargetUri);
            if (!workbookPart.Package.PartExists(target) ||
                !XlsbPivotTables.HasWorkbookSource(workbookPart.Package.GetPart(target), cancellationToken))
            {
                yield return id;
            }
        }
    }

    // On a limited sheet the cells and rows outside the range are counted and passed over, the
    // content around the cells is judged now so a file that fails changes nothing, and locations
    // that the transform drops wholly outside the range are not read.
    private static SheetPlan ReadSheet(
        XlsbExtractWorkbook workbook,
        XlsbSheet sheet,
        CellArea? range,
        ExtractTaintModel model,
        List<FormulaLocation> locations,
        HashSet<uint> usedStrings,
        ref long stringReferences,
        CancellationToken cancellationToken)
    {
        SheetPlan plan = new();
        using Stream stream = sheet.Part!.GetStream(FileMode.Open, FileAccess.Read);
        Biff12Reader reader = new(new BufferedStream(stream, BufferSize));
        string part = $"Sheet '{sheet.Name}'";
        uint row = 0;

        // Positions matter only while a sheet is limited; without one nothing reads them, so a
        // workbook extracted without ranges is read exactly as before.
        bool placed = model.HasLimitedSheets;
        IReadOnlyList<CellArea>? conditionalFormat = null;
        List<Biff12Record>? around = range is null ? null : [];
        bool inCells = false;

        // The formula cell the current record directly follows: its position, its own taint
        // (null for a PtgExp cell), the anchor a PtgExp cell names, and whether it is deleted.
        (uint Row, uint Column, FormulaTaint? Taint, (uint, uint)? Anchor, bool Outside)? previous = null;
        List<(uint Row, uint Column, (uint, uint) Anchor)> unresolvedMembers = [];
        IEnumerable<Biff12Record> records = Read(reader, cancellationToken);
        foreach ((Biff12Record record, bool outside) in range is null
            ? records.Select(record => (record, false))
            : XlsbKeptRange.PlaceCells(records, range, sheet.Name))
        {
            XlsbSheetRecordRole role = XlsbExtractRecords.SheetRole(record.Type);
            (uint Row, uint Column, FormulaTaint? Taint, (uint, uint)? Anchor, bool Outside)? formulaCell = previous;
            previous = null;
            if (around is not null)
            {
                if (record.Type is XlsbExtractRecords.BeginSheetData or XlsbExtractRecords.EndSheetData)
                {
                    inCells = record.Type == XlsbExtractRecords.BeginSheetData;
                }
                else if (!inCells)
                {
                    around.Add(record);
                }
            }

            if (range is not null && XlsbExtractRecords.IsCell(record.Type))
            {
                if (outside)
                {
                    plan.RemovedCells++;
                }
                else
                {
                    CellArea cell = CellArea.Cell((int)row + 1, (int)record.ReadUInt32(0) + 1);
                    plan.KeptExtent = plan.KeptExtent?.Union(cell) ?? cell;
                }
            }

            if (placed)
            {
                conditionalFormat = XlsbKeptRange.ConditionalFormatAreas(record) ??
                    (record.Type is XlsbExtractRecords.EndConditionalFormatting or XlsbExtractRecords.EndConditionalFormatting14 ? null : conditionalFormat);
            }

            switch (role)
            {
                case XlsbSheetRecordRole.Unknown:
                    throw XlsbExtractRecords.UnknownRecord(record.Type, part);

                case XlsbSheetRecordRole.FormulaFree:
                    XlsbExtractRecords.RequireKnownFutureRecordHeader(record, part);
                    if (record.Type == XlsbExtractRecords.RowHeader)
                    {
                        row = record.ReadUInt32(0);
                    }

                    break;

                case XlsbSheetRecordRole.CellFormula:
                    {
                        XlsbFormulaSpan span = XlsbExtractRecords.CellFormula(record);
                        uint column = record.ReadUInt32(0);
                        XlsbTokens tokens = XlsbTokens.Walk(span.Tokens(record), new XlsbFormulaOrigin((int)row + 1, (int)column + 1));
                        if (tokens.SharedRow is uint anchorRow)
                        {
                            // A deleted cell is not frozen.
                            (uint, uint) anchor = (anchorRow, SharedColumn(record, span));
                            if (!outside && plan.Ranges.ContainsKey(anchor))
                            {
                                plan.FrozenCells += plan.MemberTaint(anchor, row, column).Freezes ? 1 : 0;
                            }
                            else if (!outside)
                            {
                                unresolvedMembers.Add((row, column, anchor));
                            }

                            previous = (row, column, null, anchor, outside);
                        }
                        else
                        {
                            FormulaTaint taint = model.Classify(workbook.References(tokens), sheet.Position);
                            plan.FrozenCells += taint.Freezes && !outside ? 1 : 0;
                            previous = (row, column, taint, null, outside);
                        }

                        break;
                    }

                case XlsbSheetRecordRole.RangeFormula:
                    {
                        if (formulaCell is not { } cell || !XlsbExtractRecords.RangeBelongsTo(record, (cell.Row, cell.Column)))
                        {
                            throw new InvalidDataException(
                                $"{part} has a shared or array formula that does not directly follow a formula cell in its range.");
                        }

                        (uint, uint) anchor = (cell.Row, cell.Column);
                        XlsbFormulaSpan span = XlsbExtractRecords.RangeFormula(record);
                        bool shared = record.Type == XlsbExtractRecords.SharedFormula;
                        XlsbFormulaOrigin origin = new((int)cell.Row + 1, (int)cell.Column + 1, Offsets: shared, Shared: shared);
                        FormulaReferences references = workbook.References(XlsbTokens.Walk(span.Tokens(record), origin));

                        // A shared formula is judged by its definition shifted over the group's
                        // range. On a limited sheet a group or array range that is not fully inside
                        // freezes, since its definition or some of its cells go.
                        CellArea? box = placed ? XlsbExtractRecords.Rectangle(record, 0) : null;
                        FormulaTaint taint = model.Classify(
                            references,
                            sheet.Position,
                            shared && box is not null ? ReferenceShift.Over(box, origin.Row, origin.Column) : ReferenceShift.None);
                        if (range is not null && !range.Contains(box!))
                        {
                            taint = taint.Or(Unreadable);
                        }

                        // The range goes with its anchor cell: when that cell is frozen for its
                        // own formula, or shares another cell's formula, the range freezes too.
                        FormulaTaint anchorTaint = cell.Taint ?? (cell.Anchor == anchor ? default : Unreadable);
                        taint = taint.Or(anchorTaint);

                        if (!plan.Ranges.TryAdd(anchor, new RangePlan(XlsbExtractRecords.RangeBox(record), taint)))
                        {
                            throw new InvalidDataException($"{part} defines two shared or array formulas at one cell.");
                        }

                        // A deleted array anchor whose range reaches inside counts as frozen, which
                        // only freezes more spill references.
                        plan.FreezesArrayAnchor |= taint.Freezes && !shared && (!cell.Outside || range!.Intersects(box!));

                        break;
                    }

                case XlsbSheetRecordRole.DataTable when range is not null:
                    plan.FreezesDataTables |= !XlsbKeptRange.DataTableInside(record, range);
                    break;

                case XlsbSheetRecordRole.SharedStringCell when !outside:
                    usedStrings.Add(SharedStringIndex(record));
                    stringReferences++;
                    break;

                case XlsbSheetRecordRole.Location:
                    {
                        // The formulas of a conditional format or a validation are relative to its
                        // cells; on a limited sheet one wholly outside is dropped, so not read.
                        IReadOnlyList<CellArea>? areas = placed ? XlsbKeptRange.LocationAreas(record, conditionalFormat) : null;
                        if (range is not null && areas is not null && OpenXmlKeptRange.IsWhollyOutside(areas, range))
                        {
                            break;
                        }

                        XlsbFormulaOrigin? origin = areas is null ? null : new XlsbFormulaOrigin(areas[0].FirstRow, areas[0].FirstColumn, Offsets: true);

                        // An empty formula is an absent one, such as the second formula of a list validation.
                        foreach (XlsbFormulaSpan span in XlsbExtractRecords.LocationFormulas(record).Where(span => span.RgceLength > 0))
                        {
                            locations.Add(new FormulaLocation(
                                FormulaLocationKind.Content,
                                XlsbExtractRecords.Describe(record.Type),
                                sheet.Position,
                                $"binary record {record.Type}",
                                workbook.References(XlsbTokens.Walk(span.Tokens(record), origin)))
                            {
                                Shift = areas is null ? ReferenceShift.None : ReferenceShift.OverList(areas),
                            });
                        }

                        break;
                    }

                case XlsbSheetRecordRole.Hyperlink:
                    // With a target, the location is a place in that target, not in this workbook.
                    // On a limited sheet a hyperlink wholly outside is dropped.
                    if (XlsbExtractRecords.Hyperlink(record) is { Location: { Length: > 0 } location } hyperlink &&
                        !OpenXmlFormulaLocations.HasExternalTarget(sheet.Part, hyperlink.RelationshipId) &&
                        !(range is not null && !range.Intersects(XlsbExtractRecords.Rectangle(record, 0))))
                    {
                        locations.Add(new FormulaLocation(
                            FormulaLocationKind.Hyperlink,
                            "hyperlink",
                            sheet.Position,
                            location,
                            OpenXmlFormulaScanner.Scan(location)));
                    }

                    break;
            }
        }

        foreach ((uint memberRow, uint memberColumn, (uint, uint) anchor) in unresolvedMembers)
        {
            plan.FrozenCells += plan.MemberTaint(anchor, memberRow, memberColumn).Freezes ? 1 : 0;
        }

        if (range is not null)
        {
            // Checked now so a file that fails changes nothing; pass 2 applies it again.
            _ = XlsbKeptRange.Apply(XlsbKeptRange.Parse(around!, sheet.Name), range, sheet.Name, plan.KeptExtent, new());
        }

        return plan;
    }

    private static IEnumerable<Biff12Record> Read(Biff12Reader reader, CancellationToken cancellationToken)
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

    // On a limited sheet the records outside the range are dropped before the loop sees them
    // (XlsbLimitedSheet), and the relationships of dropped hyperlinks no kept one uses go after.
    private static (int Frozen, int Indirect, int UserFunctions, bool Changed) RewriteSheet(
        XlsbExtractWorkbook workbook,
        XlsbSheet sheet,
        SheetPlan plan,
        CellArea? range,
        ExtractTaintModel model,
        NameRenumbering names,
        Dictionary<uint, uint> stringMap,
        bool dropDataTables,
        string workbookPath,
        CancellationToken cancellationToken)
    {
        int frozen = 0;
        int indirect = 0;
        int userFunctions = 0;
        XlsbLimitedSheet? limited = range is null ? null : new(range, plan.KeptExtent, sheet.Name);
        bool changed = RewritePart(sheet.Part!, workbookPath, (reader, output) =>
        {
            bool changed = false;
            // BrtCellMeta belongs to the cell it precedes, with any BrtValueMeta records between
            // them (Excel writes CellMeta, ValueMeta, formula for a dynamic array). They are held
            // until that cell is judged.
            Biff12Record? pendingCellMeta = null;
            List<Biff12Record> pendingValueMeta = [];
            uint row = 0;

            // The formula cell the current record directly follows, and whether it stays a formula.
            (uint Row, uint Column, bool Kept)? previous = null;
            IEnumerable<Biff12Record> records = Read(reader, cancellationToken);
            foreach (Biff12Record record in limited?.Filter(records) ?? records)
            {
                if (record.Type == XlsbExtractRecords.CellMeta)
                {
                    WritePending(output, ref pendingCellMeta, pendingValueMeta);
                    pendingCellMeta = record;
                    previous = null;
                    continue;
                }

                if (record.Type == XlsbExtractRecords.ValueMeta && pendingCellMeta is not null)
                {
                    pendingValueMeta.Add(record);
                    previous = null;
                    continue;
                }

                (uint Row, uint Column, bool Kept)? formulaCell = previous;
                previous = null;
                Biff12Record? write = record;
                switch (XlsbExtractRecords.SheetRole(record.Type))
                {
                    case XlsbSheetRecordRole.FormulaFree when record.Type == XlsbExtractRecords.RowHeader:
                        row = record.ReadUInt32(0);
                        break;

                    case XlsbSheetRecordRole.CellFormula:
                        {
                            XlsbFormulaSpan span = XlsbExtractRecords.CellFormula(record);
                            uint column = record.ReadUInt32(0);
                            XlsbTokens tokens = XlsbTokens.Walk(span.Tokens(record), new XlsbFormulaOrigin((int)row + 1, (int)column + 1));
                            FormulaTaint taint = tokens.SharedRow is uint anchorRow
                                ? plan.MemberTaint((anchorRow, SharedColumn(record, span)), row, column)
                                : model.Classify(workbook.References(tokens), sheet.Position);
                            if (taint.Freezes)
                            {
                                // A value cell is no dynamic array: its cell metadata goes, and
                                // its value metadata stays.
                                if (pendingCellMeta is not null)
                                {
                                    pendingCellMeta = null;
                                    changed = true;
                                }

                                write = XlsbFormulaCells.ToValueRecord(record);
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
                            else
                            {
                                write = names.Rewrite(record, [span]);
                            }

                            previous = (row, column, !taint.Freezes);
                            break;
                        }

                    case XlsbSheetRecordRole.RangeFormula:
                        {
                            // Pass 1 proved that a range record follows the formula cell it belongs to.
                            (uint Row, uint Column, bool Kept) cell = formulaCell ??
                                throw new InvalidOperationException("A range record does not follow a formula cell.");
                            bool keep = !plan.Ranges[(cell.Row, cell.Column)].Taint.Freezes;
                            if (keep && !cell.Kept)
                            {
                                throw new InvalidOperationException("A kept range would follow a frozen anchor cell.");
                            }

                            write = keep ? names.Rewrite(record, [XlsbExtractRecords.RangeFormula(record)]) : null;
                            break;
                        }

                    case XlsbSheetRecordRole.DataTable when dropDataTables || (range is not null && !XlsbKeptRange.DataTableInside(record, range)):
                        write = null;
                        frozen++;
                        break;

                    case XlsbSheetRecordRole.SharedStringCell:
                        {
                            uint newIndex = stringMap[SharedStringIndex(record)];
                            if (newIndex != record.ReadUInt32(8))
                            {
                                byte[] data = (byte[])record.Data.Clone();
                                BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), newIndex);
                                write = new Biff12Record(record.Type, data);
                            }

                            break;
                        }

                    case XlsbSheetRecordRole.Location:
                        write = names.Rewrite(record, XlsbExtractRecords.LocationFormulas(record));
                        break;
                }

                WritePending(output, ref pendingCellMeta, pendingValueMeta);
                if (write is { } kept)
                {
                    changed |= kept.Type != record.Type || !ReferenceEquals(kept.Data, record.Data);
                    Biff12Writer.Write(output, kept);
                }
                else
                {
                    changed = true;
                }
            }

            WritePending(output, ref pendingCellMeta, pendingValueMeta);
            return changed || limited?.Changed == true;
        }, cancellationToken);

        foreach (string id in limited?.Hyperlinks.ToDelete ?? [])
        {
            if (sheet.Part!.RelationshipExists(id))
            {
                sheet.Part.DeleteRelationship(id);
            }
        }

        return (frozen, indirect, userFunctions, changed);
    }

    private static void WritePending(Stream output, ref Biff12Record? cellMeta, List<Biff12Record> valueMeta)
    {
        if (cellMeta is { } record)
        {
            Biff12Writer.Write(output, record);
            cellMeta = null;
        }

        foreach (Biff12Record held in valueMeta)
        {
            Biff12Writer.Write(output, held);
        }

        valueMeta.Clear();
    }

    // Returns the table's column formulas that freeze.
    private static int ReadTable(XlsbExtractWorkbook workbook, XlsbTable table, ExtractTaintModel model, CancellationToken cancellationToken)
    {
        int frozen = 0;
        foreach (Biff12Record record in XlsbPackage.ReadAllRecords(table.Part, cancellationToken))
        {
            if (!XlsbExtractRecords.IsTableRecord(record.Type))
            {
                throw XlsbExtractRecords.UnknownRecord(record.Type, $"Table '{table.DisplayName}'");
            }

            XlsbExtractRecords.RequireKnownFutureRecordHeader(record, $"Table '{table.DisplayName}'");

            if (record.Type is XlsbExtractRecords.ListCalculatedColumnFormula or XlsbExtractRecords.ListTotalsRowFormula &&
                TableFormulaFreezes(workbook, table, model, record))
            {
                frozen++;
            }
        }

        return frozen;
    }

    // A frozen column formula is dropped: the cells keep their saved values. As for .xlsx, the
    // totals-row function (BrtBeginListCol.ilta) stays.
    private static void RewriteTable(
        XlsbExtractWorkbook workbook,
        XlsbTable table,
        ExtractTaintModel model,
        NameRenumbering names,
        string workbookPath,
        CancellationToken cancellationToken)
    {
        _ = RewritePart(table.Part, workbookPath, (reader, output) =>
        {
            bool changed = false;
            while (reader.TryRead(out Biff12Record record))
            {
                Biff12Record write = record;
                if (record.Type is XlsbExtractRecords.ListCalculatedColumnFormula or XlsbExtractRecords.ListTotalsRowFormula)
                {
                    if (TableFormulaFreezes(workbook, table, model, record))
                    {
                        changed = true;
                        continue;
                    }

                    write = names.Rewrite(record, [XlsbExtractRecords.TableColumnFormula(record)]);
                    changed |= !ReferenceEquals(write.Data, record.Data);
                }

                Biff12Writer.Write(output, write);
            }

            return changed;
        }, cancellationToken);
    }

    // A column formula applies down the whole column, so a relative coordinate into a limited
    // sheet has no known cell (shift null), as in .xlsx.
    private static bool TableFormulaFreezes(XlsbExtractWorkbook workbook, XlsbTable table, ExtractTaintModel model, Biff12Record record) =>
        model.Classify(
            workbook.References(XlsbTokens.Walk(XlsbExtractRecords.TableColumnFormula(record).Tokens(record))),
            table.Sheet,
            shift: null).Freezes;

    /// <summary>
    /// Reads the kept pivot tables: the caches they use (BrtBeginSXView.idCache) and each cache's
    /// source as a location.
    /// </summary>
    private static HashSet<uint> ScanPivotTables(
        XlsbExtractWorkbook workbook,
        ExtractTaintModel model,
        IEnumerable<int> keptSheets,
        List<FormulaLocation> locations,
        CancellationToken cancellationToken)
    {
        HashSet<uint> used = [];
        foreach (int sheet in keptSheets)
        {
            foreach (PackagePart pivotTable in XlsbPackage.GetRelatedParts(workbook.Sheets[sheet].Part!, XlsbExtractWorkbook.PivotTableRelationship))
            {
                used.Add(XlsbPivotTables.CacheId(pivotTable, cancellationToken));
                PackagePart? cache = XlsbPackage
                    .GetRelatedParts(pivotTable, XlsbExtractWorkbook.PivotCacheDefinitionRelationship)
                    .SingleOrDefault();
                (string text, FormulaReferences references) = cache is null
                    ? ("no pivot cache", FormulaReferences.Unreadable)
                    : XlsbPivotTables.CacheSource(cache, model, cancellationToken);
                locations.Add(new FormulaLocation(FormulaLocationKind.Content, "pivot table", sheet, text, references));
            }
        }

        return used;
    }

    private static void CompactSharedStrings(
        PackagePart part,
        Dictionary<uint, uint> stringMap,
        long stringReferences,
        string workbookPath,
        CancellationToken cancellationToken)
    {
        uint entries = 0;
        _ = RewritePart(part, workbookPath, (reader, output) =>
        {
            while (reader.TryRead(out Biff12Record record))
            {
                switch (record.Type)
                {
                    case XlsbExtractRecords.BeginSst:
                        {
                            // BrtBeginSst (2.4.231): cstTotal (4), cstUnique (4).
                            record.RequireLength(8);
                            byte[] data = (byte[])record.Data.Clone();
                            BinaryPrimitives.WriteUInt32LittleEndian(data, (uint)Math.Min(stringReferences, uint.MaxValue));
                            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), (uint)stringMap.Count);
                            Biff12Writer.Write(output, new Biff12Record(record.Type, data));
                            break;
                        }

                    case XlsbExtractRecords.SstItem:
                        if (stringMap.ContainsKey(entries++))
                        {
                            Biff12Writer.Write(output, record);
                        }

                        break;

                    case XlsbExtractRecords.EndSst or XlsbExtractRecords.FrtBegin or XlsbExtractRecords.FrtEnd or
                        XlsbExtractRecords.AlternateContentBegin or XlsbExtractRecords.AlternateContentEnd or XlsbExtractRecords.Uid:
                        Biff12Writer.Write(output, record);
                        break;

                    default:
                        throw XlsbExtractRecords.UnknownRecord(record.Type, "The shared-string table");
                }
            }

            return true;
        }, cancellationToken);

        if (stringMap.Count > 0 && stringMap.Keys.Max() >= entries)
        {
            throw new InvalidDataException($"A cell uses shared string {stringMap.Keys.Max()}, but the workbook has only {entries}.");
        }
    }

    // Returns the deleted defined names and links to other workbooks.
    private static (int RemovedNames, int RemovedExternalLinks) RewriteWorkbookPart(
        XlsbExtractWorkbook workbook,
        ExtractTaintModel model,
        SheetSelection selection,
        NameRenumbering names,
        HashSet<uint> keptPivotCaches,
        bool requestFullCalculation,
        CancellationToken cancellationToken)
    {
        PackagePart workbookPart = workbook.WorkbookPart;
        int[] newPosition = Enumerable.Repeat(-1, workbook.Sheets.Count).ToArray();
        for (int index = 0; index < selection.Kept.Count; index++)
        {
            newPosition[selection.Kept[index]] = index;
        }

        // Links to other workbooks go; the others keep their order.
        IReadOnlyList<XlsbSupportingLink> links = workbook.SupportingLinks;
        int[] newLink = new int[links.Count];
        int keptLinks = 0;
        int? self = null;
        for (int index = 0; index < links.Count; index++)
        {
            newLink[index] = links[index].Kind == XlsbSupportingLinkKind.ExternalWorkbook ? -1 : keptLinks++;
            if (links[index].Kind == XlsbSupportingLinkKind.Self)
            {
                self ??= newLink[index];
            }
        }

        int removedExternalLinks = links.Count - keptLinks;
        bool dropExternals = removedExternalLinks > 0 && keptLinks == 0;
        if (removedExternalLinks > 0 && keptLinks > 0 && self is null)
        {
            throw ExtractFailureException.Unsupported(
                "The workbook links to other workbooks and to add-ins but has no reference to itself, a layout this tool does not rewrite.");
        }

        Dictionary<int, int> nameByRecord = workbook.Names
            .Select((name, index) => (name.RecordIndex, index))
            .ToDictionary(pair => pair.RecordIndex, pair => pair.index);
        int firstVisible = selection.Kept.First(sheet => workbook.Sheets[sheet].Visible);
        int sheetIndex = 0;
        int removedNames = 0;
        bool inExternals = false;
        List<Biff12Record> output = new(workbook.Records.Count);
        for (int index = 0; index < workbook.Records.Count; index++)
        {
            Biff12Record record = workbook.Records[index];
            switch (record.Type)
            {
                case XlsbExtractRecords.BeginExternals:
                    inExternals = true;
                    break;

                case XlsbExtractRecords.EndExternals:
                    inExternals = false;
                    if (dropExternals)
                    {
                        continue;
                    }

                    break;

                case XlsbExtractRecords.BundleSheet:
                    if (newPosition[sheetIndex++] < 0)
                    {
                        workbookPart.DeleteRelationship(workbook.Sheets[sheetIndex - 1].RelationshipId);
                        continue;
                    }

                    break;

                case XlsbExtractRecords.Name:
                    {
                        int name = nameByRecord[index];
                        if (model.IsNameTainted(name))
                        {
                            removedNames++;
                            continue;
                        }

                        record = names.Rewrite(record, [workbook.Names[name].Formula]);
                        if (workbook.Names[name].Info.LocalSheet is int local)
                        {
                            byte[] data = record.Data == workbook.Records[index].Data ? (byte[])record.Data.Clone() : record.Data;
                            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(5), (uint)newPosition[local]);
                            record = new Biff12Record(record.Type, data);
                        }

                        break;
                    }

                case XlsbExtractRecords.SupBookSrc:
                    workbookPart.DeleteRelationship(record.ReadWideString(0, out _)!);
                    continue;

                case XlsbExtractRecords.ExternSheet:
                    record = RewriteXtis(workbook, record, newPosition, newLink, self);
                    break;

                case XlsbExtractRecords.BookView:
                    {
                        // BrtBookView (2.4.313): itabFirst at 20 and itabCur at 24.
                        record.RequireLength(28);
                        byte[] data = (byte[])record.Data.Clone();
                        foreach (int offset in new[] { 20, 24 })
                        {
                            uint old = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset));
                            int target = old < newPosition.Length && newPosition[old] >= 0 && workbook.Sheets[(int)old].Visible
                                ? newPosition[old]
                                : newPosition[firstVisible];
                            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(offset), (uint)target);
                        }

                        record = new Biff12Record(record.Type, data);
                        break;
                    }

                case XlsbExtractRecords.BeginPivotCacheId:
                    {
                        // BrtBeginPivotCacheID (2.4.169): idSx (4), RelID.
                        if (keptPivotCaches.Contains(record.ReadUInt32(0)))
                        {
                            break;
                        }

                        if (record.ReadWideString(4, out _) is { } relationshipId)
                        {
                            workbookPart.DeleteRelationship(relationshipId);
                        }

                        while (workbook.Records[index].Type != XlsbExtractRecords.EndPivotCacheId)
                        {
                            index++;
                            if (index >= workbook.Records.Count)
                            {
                                throw new InvalidDataException("A pivot cache id record group is not closed.");
                            }
                        }

                        continue;
                    }

                case XlsbExtractRecords.BeginWebPubItems:
                    // Web-publish items name sheets and ranges that may be removed, as
                    // webPublishObjects does in .xlsx; BrtWebOpt holds only page settings and stays.
                    index = XlsbExtractWorkbook.EndOfWebPublishItems(workbook.Records, index);
                    continue;

                case XlsbExtractRecords.EndPivotCacheIds when output[^1].Type == XlsbExtractRecords.BeginPivotCacheIds:
                    // An emptied list goes too.
                    output.RemoveAt(output.Count - 1);
                    continue;

                case XlsbExtractRecords.CalcProp when requestFullCalculation:
                    record = XlsbFormulaCells.RequestFullCalculation(record);
                    break;
            }

            if (!(dropExternals && inExternals))
            {
                output.Add(record);
            }
        }

        foreach (PackageRelationship link in workbookPart
            .GetRelationshipsByType(OpenXmlExtractWorkbook.ExternalLinkRelationship)
            .ToArray())
        {
            workbookPart.DeleteRelationship(link.Id);
        }

        cancellationToken.ThrowIfCancellationRequested();
        using Stream destination = workbookPart.GetStream(FileMode.Create, FileAccess.Write);
        using BufferedStream buffered = new(destination, BufferSize);
        foreach (Biff12Record record in output)
        {
            Biff12Writer.Write(buffered, record);
        }

        return (removedNames, removedExternalLinks);
    }

    /// <summary>
    /// Rewrites BrtExternSheet with the same entries in the same order. An entry of this workbook
    /// whose sheets are all kept names their new positions; one that touches a removed sheet, and
    /// one of a removed link to another workbook, becomes "sheet not found" (−1, −1) of this
    /// workbook, as Excel writes after deleting a sheet. No kept formula uses those entries: a
    /// formula that read them was frozen or failed the file.
    /// </summary>
    private static Biff12Record RewriteXtis(
        XlsbExtractWorkbook workbook,
        Biff12Record record,
        int[] newPosition,
        int[] newLink,
        int? self)
    {
        byte[] data = (byte[])record.Data.Clone();
        for (int index = 0; index < workbook.Xtis.Count; index++)
        {
            XlsbXti xti = workbook.Xtis[index];
            if (xti.SupportingLink >= newLink.Length)
            {
                throw new InvalidDataException($"Xti {index} names supporting link {xti.SupportingLink}, which does not exist.");
            }

            XlsbSupportingLinkKind kind = workbook.SupportingLinks[(int)xti.SupportingLink].Kind;
            (int link, int first, int last) = kind switch
            {
                XlsbSupportingLinkKind.ExternalWorkbook => (self ?? 0, XlsbXti.SheetNotFound, XlsbXti.SheetNotFound),
                XlsbSupportingLinkKind.Self when workbook.IsSheetRange(xti.FirstSheet, xti.LastSheet) =>
                    Enumerable.Range(Math.Min(xti.FirstSheet, xti.LastSheet), Math.Abs(xti.LastSheet - xti.FirstSheet) + 1)
                        .Any(sheet => newPosition[sheet] < 0)
                        ? (newLink[xti.SupportingLink], XlsbXti.SheetNotFound, XlsbXti.SheetNotFound)
                        : (newLink[xti.SupportingLink], newPosition[xti.FirstSheet], newPosition[xti.LastSheet]),
                XlsbSupportingLinkKind.Self when xti.FirstSheet == xti.LastSheet &&
                    xti.FirstSheet is XlsbXti.SheetNotFound or XlsbXti.WorkbookLevel =>
                    (newLink[xti.SupportingLink], xti.FirstSheet, xti.LastSheet),
                XlsbSupportingLinkKind.Self =>
                    throw new InvalidDataException($"Xti {index} names sheets {xti.FirstSheet} to {xti.LastSheet}, which do not exist."),
                _ => (newLink[xti.SupportingLink], xti.FirstSheet, xti.LastSheet),
            };

            Span<byte> entry = data.AsSpan(4 + (index * 12), 12);
            BinaryPrimitives.WriteUInt32LittleEndian(entry, (uint)link);
            BinaryPrimitives.WriteInt32LittleEndian(entry[4..], first);
            BinaryPrimitives.WriteInt32LittleEndian(entry[8..], last);
        }

        return new Biff12Record(record.Type, data);
    }

    private static uint SharedStringIndex(Biff12Record record)
    {
        // BrtCellIsst (2.4.324): Cell (8), isst (4).
        if (record.Data.Length != 12)
        {
            throw new InvalidDataException("A shared-string cell record is not 12 bytes.");
        }

        return record.ReadUInt32(8);
    }

    /// <summary>
    /// Streams a part through <paramref name="copy"/> into a staging file and writes the result
    /// back only when <paramref name="copy"/> reports a change, so an unchanged part keeps its
    /// exact bytes.
    /// </summary>
    /// <returns>Whether the part was rewritten.</returns>
    internal static bool RewritePart(
        PackagePart part,
        string workbookPath,
        Func<Biff12Reader, Stream, bool> copy,
        CancellationToken cancellationToken)
    {
        string stagingPath = Path.Combine(
            Path.GetDirectoryName(workbookPath)!,
            $".xlclean-{Guid.NewGuid():N}.part.tmp");
        try
        {
            bool changed;
            using (Stream source = part.GetStream(FileMode.Open, FileAccess.Read))
            using (FileStream staging = new(stagingPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, BufferSize))
            {
                changed = copy(new Biff12Reader(new BufferedStream(source, BufferSize)), staging);
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (!changed)
            {
                return false;
            }

            using FileStream transformed = new(stagingPath, FileMode.Open, FileAccess.Read, FileShare.Read, BufferSize);
            using Stream destination = part.GetStream(FileMode.Create, FileAccess.Write);
            transformed.CopyTo(destination, BufferSize);
            return true;
        }
        finally
        {
            WorkbookBatchPipeline.TryDeleteStagingFile(stagingPath);
        }
    }

    /// <summary>A shared or array range: the cells it covers and whether it freezes with its cells.</summary>
    private sealed record RangePlan(XlsbCellRange Box, FormulaTaint Taint);

    /// <summary>What pass 1 learned about one kept worksheet.</summary>
    private sealed class SheetPlan
    {
        /// <summary>Gets each shared or array range by its anchor, the formula cell its record follows.</summary>
        public Dictionary<(uint Row, uint Column), RangePlan> Ranges { get; } = [];

        /// <summary>Gets or sets the number of formula cells pass 2 will freeze.</summary>
        public int FrozenCells { get; set; }

        /// <summary>Gets or sets a value indicating whether an array formula freezes.</summary>
        public bool FreezesArrayAnchor { get; set; }

        /// <summary>Gets or sets a value indicating whether a data table reaches outside the kept range, which freezes every data table.</summary>
        public bool FreezesDataTables { get; set; }

        /// <summary>Gets or sets the number of cells outside the kept range, which pass 2 deletes.</summary>
        public int RemovedCells { get; set; }

        /// <summary>Gets or sets the extent of the cells inside the kept range; null when none is.</summary>
        public CellArea? KeptExtent { get; set; }

        // A cell that shares a formula no range defines, or a range that does not cover it,
        // cannot be read, so it is frozen.
        public FormulaTaint MemberTaint((uint Row, uint Column) anchor, uint row, uint column) =>
            Ranges.TryGetValue(anchor, out RangePlan? range) && range.Box.Contains(row, column) ? range.Taint : Unreadable;
    }
}

/// <summary>Renumbers defined-name indices in kept formulas after names are deleted.</summary>
internal sealed class NameRenumbering
{
    private readonly XlsbExtractWorkbook workbook;
    private readonly int[] newIndex;

    public NameRenumbering(XlsbExtractWorkbook workbook, ExtractTaintModel model)
        : this(workbook, model.IsNameTainted)
    {
    }

    public NameRenumbering(XlsbExtractWorkbook workbook, Func<int, bool> removed)
    {
        this.workbook = workbook;
        newIndex = new int[workbook.Names.Count];
        int next = 0;
        for (int index = 0; index < newIndex.Length; index++)
        {
            newIndex[index] = removed(index) ? -1 : next++;
        }
    }

    /// <summary>
    /// Returns <paramref name="record"/> with every PtgName, and every PtgNameX of this workbook,
    /// in the given formulas pointing at the name's new position; the same record when nothing
    /// changes.
    /// </summary>
    /// <exception cref="InvalidOperationException">A kept formula uses a deleted name; the taint model rules this out.</exception>
    public Biff12Record Rewrite(Biff12Record record, IEnumerable<XlsbFormulaSpan> formulas, bool requireReadable = false)
    {
        byte[]? data = null;
        foreach (XlsbFormulaSpan span in formulas)
        {
            // An empty formula, such as an absent second validation formula, has no tokens.
            if (span.RgceLength == 0)
            {
                continue;
            }

            XlsbTokens tokens = XlsbTokens.Walk(span.Tokens(record));
            if (requireReadable && tokens.IsUnreadable)
            {
                throw ExtractFailureException.Unsupported("Cannot verify a formula while removing report names. Use --keep-metadata.");
            }

            if (tokens.Names.Count == 0)
            {
                continue;
            }

            data ??= (byte[])record.Data.Clone();
            tokens.RenumberNames(data.AsSpan(span.RgceOffset, span.RgceLength), token =>
            {
                if (token.Ixti is { } ixti && workbook.ResolveXti(ixti) is not (XlsbSupportingLinkKind.Self, XlsbXti.WorkbookLevel, XlsbXti.WorkbookLevel))
                {
                    return null;
                }

                int old = (int)token.NameIndex - 1;
                return old >= 0 && old < newIndex.Length && newIndex[old] >= 0
                    ? (uint)(newIndex[old] + 1)
                    : throw new InvalidOperationException($"A kept formula uses defined name {token.NameIndex}, which was deleted.");
            });
        }

        return data is null || data.AsSpan().SequenceEqual(record.Data) ? record : new Biff12Record(record.Type, data);
    }
}
