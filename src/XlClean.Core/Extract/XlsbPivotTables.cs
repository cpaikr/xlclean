namespace XlClean.Core.Extract;

using System.IO.Packaging;

/// <summary>What .xlsb sheet extraction reads from pivot table and pivot cache parts.</summary>
internal static class XlsbPivotTables
{
    // BrtBeginPCDField (2.4.136) flags bit 8, byte 1 bit 0: fLoadFmla, a calculated field. Excel 16
    // writes 00 01 there for a calculated field and 04 00 (fSrcField) for a source field.
    private const byte CalculatedFieldFlag = 0x01;

    /// <summary>The cache a pivot table uses: BrtBeginSXView (2.4.278) idCache, at offset 28.</summary>
    public static uint CacheId(PackagePart pivotTable, CancellationToken cancellationToken)
    {
        uint? cache = null;
        foreach (Biff12Record record in XlsbPackage.ReadAllRecords(pivotTable, cancellationToken))
        {
            if (record.Type == XlsbExtractRecords.BeginSXView)
            {
                cache = cache is null
                    ? record.ReadUInt32(28)
                    : throw new InvalidDataException($"Pivot table part '{pivotTable.Uri}' has more than one pivot table.");
            }
        }

        return cache ?? throw new InvalidDataException($"Pivot table part '{pivotTable.Uri}' has no BrtBeginSXView record.");
    }

    /// <summary>
    /// The source of a pivot cache as a location: BrtBeginPCDSource (2.4.166) iSrcType, and for a
    /// worksheet source BrtBeginPCDSRange (2.4.167).
    /// </summary>
    /// <exception cref="ExtractFailureException">The cache has calculated fields or items.</exception>
    public static (string Text, FormulaReferences References) CacheSource(
        PackagePart cache,
        ExtractTaintModel model,
        CancellationToken cancellationToken)
    {
        uint? sourceType = null;
        Biff12Record? range = null;
        foreach (Biff12Record record in XlsbPackage.ReadAllRecords(cache, cancellationToken))
        {
            switch (record.Type)
            {
                case XlsbExtractRecords.BeginPcdSource:
                    sourceType = record.ReadUInt32(0);
                    break;

                case XlsbExtractRecords.BeginPcdSRange:
                    range = record;
                    break;

                // Calculated fields and items are PivotParsedFormulas, which can hold defined-name
                // indices this tool would have to renumber.
                case XlsbExtractRecords.BeginPcdField when record.Data.Length > 1 && (record.Data[1] & CalculatedFieldFlag) != 0:
                case XlsbExtractRecords.BeginPcdCalcItem or XlsbExtractRecords.BeginPcdCalcMem or
                    XlsbExtractRecords.BeginPcdCalcMem14 or XlsbExtractRecords.BeginPcdCalcMemExt or XlsbExtractRecords.PcdCalcMem15:
                    throw ExtractFailureException.Unsupported(
                        "A kept pivot table's cache has calculated fields or items, which this tool does not rewrite in .xlsb workbooks.");
            }
        }

        switch (sourceType)
        {
            case 1:
                // A connection, not a workbook range.
                return ("external data connection", FormulaReferences.None);
            case 0 when range is { } source:
                return Range(source, model);
            default:
                return ($"cache source type {sourceType?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "missing"}", FormulaReferences.Unreadable);
        }
    }

    /// <summary>
    /// Whether a pivot cache's source is a worksheet range, table, or defined name of this
    /// workbook, so that, unused, it can be deleted. Caches of external data, OLAP cubes (which
    /// cube functions may use without a pivot table), consolidations, and scenarios are kept.
    /// </summary>
    public static bool HasWorkbookSource(PackagePart cache, CancellationToken cancellationToken)
    {
        uint? sourceType = null;
        Biff12Record? range = null;
        foreach (Biff12Record record in XlsbPackage.ReadAllRecords(cache, cancellationToken))
        {
            switch (record.Type)
            {
                case XlsbExtractRecords.BeginPcdSource:
                    sourceType = record.ReadUInt32(0);
                    break;
                case XlsbExtractRecords.BeginPcdSRange:
                    range = record;
                    break;
            }
        }

        return sourceType == 0 &&
            range is { Data.Length: >= 3 } source &&
            (source.Data[2] & 0x1) == 0 &&
            ((source.Data[0] & 0x1) != 0 || (source.Data[2] & 0x2) != 0);
    }

    private static (string Text, FormulaReferences References) Range(Biff12Record record, ExtractTaintModel model)
    {
        // Three flag bytes: fName (byte 0, bit 0), fBuiltIn (byte 1, bit 0), fLoadRelId (byte 2,
        // bit 0), fLoadSheet (byte 2, bit 1); then sheetName, relId, namedRange, and range, each
        // present as flagged.
        record.RequireLength(3);
        bool named = (record.Data[0] & 0x1) != 0;
        bool external = (record.Data[2] & 0x1) != 0;
        bool scoped = (record.Data[2] & 0x2) != 0;
        int offset = 3;
        string? sheet = scoped ? record.ReadWideString(offset, out offset) : null;
        if (external)
        {
            FormulaReferences.Builder builder = new();
            builder.MarkExternal();
            return ("another workbook", builder.Build());
        }

        if (named)
        {
            string name = record.ReadWideString(offset, out _) ?? string.Empty;
            if (!model.HasNameOrTable(name))
            {
                return (name, FormulaReferences.Unreadable);
            }

            FormulaReferences.Builder builder = new();
            builder.AddName(new NameReference(sheet, name));
            return (name, builder.Build());
        }

        if (sheet is null)
        {
            return ("a range without a sheet", FormulaReferences.Unreadable);
        }

        // The range is an RfX (rwFirst, rwLast, colFirst, colLast); one that cannot be read is
        // reported as a computed range, which taints while any sheet is limited, as in .xlsx.
        record.RequireLength(offset + 16);
        FormulaReferences.Builder references = new();
        references.AddSheet(new SheetSpan(sheet, null));
        uint firstRow = record.ReadUInt32(offset);
        uint lastRow = record.ReadUInt32(offset + 4);
        uint firstColumn = record.ReadUInt32(offset + 8);
        uint lastColumn = record.ReadUInt32(offset + 12);
        if (firstRow <= lastRow && lastRow < CellArea.MaximumRow && firstColumn <= lastColumn && lastColumn < CellArea.MaximumColumn)
        {
            CellArea area = new((int)firstRow + 1, (int)firstColumn + 1, (int)lastRow + 1, (int)lastColumn + 1);
            references.AddArea(AreaReference.Fixed(new SheetSpan(sheet, null), area));
            return ($"{sheet}!{area}", references.Build());
        }

        references.MarkComputedRange();
        return (sheet, references.Build());
    }
}
