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
/// The reference check shares <see cref="OpenXmlFormulaScanner"/> with the transform, so a scanner
/// defect can pass it. The cell comparison and the Excel round trip are the independent checks.
/// </para>
/// </remarks>
internal static class OpenXmlExtractVerifier
{
    private const string ExternalLinkContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

    private static readonly XNamespace Main = OpenXmlExtractWorkbook.Main;

    /// <returns>Whether the source had a VBA project that the output no longer has.</returns>
    public static bool Verify(
        string sourcePath,
        string outputPath,
        IReadOnlyList<string> sheetNames,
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

        ExtractPackageComparison.Compare(
            source,
            output,
            rewritten,
            ExtractPackageComparison.RemovableRelationships(
                source,
                sourceBook.WorkbookPart,
                removedSource.Select(sheet => sheet.RelationshipId),
                keptSource.Select(sheet => sheet.Part!),
                OpenXmlFormulaLocations.HasWorkbookSource,
                keepVbaProject));
        bool removedVbaProject = ExtractVbaProject.Verify(sourceBook.WorkbookPart, output, keepVbaProject);

        ExtractTaintModel sourceModel = sourceBook.CreateModel([]);
        ExtractTaintModel outputModel = outputBook.CreateModel([], userFunctionsRemoved: removedVbaProject);
        ReferenceChecker references = new(sourceBook, outputBook, sourceModel, outputModel, outputBook.CreateModel([], spillAnchorsFrozen: true));
        CellFindings findings = new();

        string[] sourceStringTable = LoadStrings(sourceStrings);
        string[] outputStringTable = LoadStrings(outputStrings);
        HashSet<int> usedOutputStrings = [];
        for (int index = 0; index < keptSource.Length; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            CompareWorksheet(
                keptSource[index],
                outputBook.Sheets[index],
                sourceStringTable,
                outputStringTable,
                usedOutputStrings,
                references,
                findings,
                cancellationToken);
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
                references.Check($"table '{table.DisplayName}'", definition.Value, table.Sheet, isCellFormula: true);
            }
        }

        CompareDefinedNames(sourceBook, outputBook, removedSource.Select(sheet => sheet.Position), findings.FrozeArrayAnchor);
        foreach (OpenXmlDefinedName name in outputBook.Names)
        {
            references.Check(
                $"defined name '{name.Info.Name}'",
                name.Element.Value,
                OpenXmlFormulaScanner.Scan(name.Element.Value, definedName: true),
                name.Info.LocalSheet,
                isCellFormula: false);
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
                isCellFormula: false);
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
        return removedVbaProject;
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

    private static void CompareWorksheet(
        OpenXmlSheet source,
        OpenXmlSheet output,
        string[] sourceStrings,
        string[] outputStrings,
        HashSet<int> usedOutputStrings,
        ReferenceChecker references,
        CellFindings findings,
        CancellationToken cancellationToken)
    {
        using Stream sourceStream = source.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using Stream outputStream = output.Part!.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader sourceReader = XmlReader.Create(sourceStream, OpenXmlPartXml.ScanSettings);
        using XmlReader outputReader = XmlReader.Create(outputStream, OpenXmlPartXml.ScanSettings);
        using IEnumerator<WorksheetItem> expected = Items(sourceReader).GetEnumerator();
        using IEnumerator<WorksheetItem> actual = Items(outputReader).GetEnumerator();

        HashSet<string> masters = new(StringComparer.Ordinal);
        HashSet<string> sharers = new(StringComparer.Ordinal);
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
                if (CompareCell(output.Name, sourceCell, outputCell, sourceStrings, outputStrings, usedOutputStrings) is { } removed)
                {
                    findings.RemovedFormulas++;
                    findings.FrozeArrayAnchor |= (string?)removed.Attribute("t") == "array";
                }

                if (outputCell.Element(Main + "f") is { } formula)
                {
                    if ((string?)formula.Attribute("t") == "dataTable")
                    {
                        findings.KeptDataTable ??= $"worksheet '{output.Name}' cell '{(string?)outputCell.Attribute("r")}'";
                    }

                    if ((string?)formula.Attribute("t") == "shared")
                    {
                        (formula.Value.Length > 0 ? masters : sharers).Add((string?)formula.Attribute("si") ?? string.Empty);
                    }

                    if (formula.Value.Length > 0)
                    {
                        references.Check(
                            $"worksheet '{output.Name}' cell '{(string?)outputCell.Attribute("r")}'",
                            formula.Value,
                            output.Position,
                            isCellFormula: true);
                    }
                }

                continue;
            }

            if (outputItem.Cell is not null || sourceItem.Token != outputItem.Token)
            {
                throw new ExtractVerificationException($"Worksheet '{output.Name}' changed at '{sourceItem.Token?.Name}'.");
            }
        }

        if (sharers.FirstOrDefault(group => !masters.Contains(group)) is { } orphan)
        {
            throw new ExtractVerificationException(
                $"Worksheet '{output.Name}' has cells sharing formula {orphan}, whose definition was removed.");
        }
    }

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
        bool frozeArrayAnchor)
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

        ExtractTaintModel model = source.CreateModel(removedSheets, frozeArrayAnchor);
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

    private static string Attributes(XElement element) =>
        string.Join(
            '\u0001',
            element.Attributes()
                .Where(attribute => !attribute.IsNamespaceDeclaration)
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

    /// <summary>What the cell comparison found across the kept worksheets.</summary>
    private sealed class CellFindings
    {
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

        public void Check(string where, string text, int? outputSheet, bool isCellFormula) =>
            Check(where, text, OpenXmlFormulaScanner.Scan(text), outputSheet, isCellFormula);

        public void Check(string where, string text, FormulaReferences references, int? outputSheet, bool isCellFormula)
        {
            FormulaTaint taint = outputModel.Classify(references, outputSheet);
            if (taint.Tainted)
            {
                throw new ExtractVerificationException(
                    $"The {where} reads a sheet or workbook the output does not have, or cannot be read: '{text}'.");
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
            if (spillModel.Classify(references, outputSheet).Tainted)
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
