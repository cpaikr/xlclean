namespace XlClean.Core.Extract;

using System.Globalization;
using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;

/// <summary>
/// Reads where the content of a limited worksheet sits on the grid, outside its cells, and applies
/// the sheet's kept range to it (plans/extract-range.md).
/// </summary>
/// <remarks>
/// <para>
/// A merged cell, hyperlink, conditional format, validation, and cell watch is kept when fully
/// inside the range and dropped when wholly outside it. A hyperlink that goes takes its
/// relationship with it when no kept hyperlink uses the same one. An auto filter, sort state,
/// scenario, sparkline, control, OLE object, table, pivot table, drawing anchor, comment, and
/// threaded comment must be fully inside. Anything that crosses the range's edge fails the file.
/// </para>
/// <para>
/// Fail closed: every child element of a limited worksheet, every extension of its
/// <c>extLst</c>, and every relationship of its part must be one this class classifies as
/// carrying no cell position or handles as above; anything else fails the file. The views, column
/// definitions, print setup, protection, page breaks, ignored-error ranges, and protected ranges
/// stay unchanged, as the design decides. So do the header and footer pictures of the legacy
/// drawing that <c>legacyDrawingHF</c> names, which sit on the printed page, not on cells.
/// </para>
/// <para>
/// The transform applies these rules and the verifier reads the output's positions with the same
/// readers, then compares the output with its source on its own.
/// </para>
/// </remarks>
internal static class OpenXmlKeptRange
{
    public const string X14Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    public const string XmNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
    public const string MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    private const string SpreadsheetDrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private const string VmlNamespace = "urn:schemas-microsoft-com:vml";
    private const string VmlExcelNamespace = "urn:schemas-microsoft-com:office:excel";
    private const string VmlOfficeNamespace = "urn:schemas-microsoft-com:office:office";
    private const string ThreadedCommentsNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    private const string RelationshipNamespace = OpenXmlExtractWorkbook.RelationshipNamespace;
    private const string ThreadedCommentRelationship = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";

    private static readonly XNamespace Main = OpenXmlExtractWorkbook.Main;
    private static readonly XNamespace X14 = X14Namespace;
    private static readonly XNamespace Xm = XmNamespace;
    private static readonly XNamespace Mc = MarkupCompatibilityNamespace;
    private static readonly XName RelationshipId = XName.Get("id", RelationshipNamespace);

    // A data-table formula's input cells: the row input, and the column input of a 2-D table.
    private static readonly string[] DataTableInputs = ["r1", "r2"];

    // Worksheet children that hold no cell position, or whose position the design leaves alone.
    // drawing, legacyDrawing, and tableParts point at parts whose positions CheckParts reads.
    private static readonly HashSet<string> PositionFree = new(StringComparer.Ordinal)
    {
        "sheetPr",
        "sheetViews",
        "sheetFormatPr",
        "cols",
        "sheetCalcPr",
        "sheetProtection",
        "protectedRanges",
        "phoneticPr",
        "printOptions",
        "pageMargins",
        "pageSetup",
        "headerFooter",
        "rowBreaks",
        "colBreaks",
        "customProperties",
        "ignoredErrors",
        "drawing",
        "legacyDrawing",
        "legacyDrawingHF",
        "drawingHF",
        "picture",
        "tableParts",
    };

    // Worksheet relationships whose targets hold no cell position of their own; a hyperlink's
    // position is its element's.
    private static readonly HashSet<string> PositionFreeRelationships = new(StringComparer.Ordinal)
    {
        RelationshipNamespace + "/hyperlink",
        RelationshipNamespace + "/printerSettings",
        RelationshipNamespace + "/image",
        RelationshipNamespace + "/customProperty",
        RelationshipNamespace + "/ctrlProp",
        RelationshipNamespace + "/control",
        RelationshipNamespace + "/oleObject",
        RelationshipNamespace + "/package",
    };

    /// <summary>How a limited sheet treats one top-level worksheet child.</summary>
    public enum ContentKind
    {
        /// <summary>Kept unchanged; it holds no cell position, or the design leaves it alone.</summary>
        PositionFree,

        /// <summary>The used range, which becomes the extent of the cells that remain.</summary>
        Dimension,

        /// <summary>A list whose items are kept inside the range and dropped wholly outside it.</summary>
        Filtered,

        /// <summary>A conditional format, kept inside the range and dropped wholly outside it.</summary>
        WholeByPosition,

        /// <summary>Content that must lie fully inside the range.</summary>
        RequiredInside,

        /// <summary>The extension list, judged per extension.</summary>
        Extensions,

        /// <summary>Content this tool does not keep within a range; it fails the file.</summary>
        Unsupported,
    }

    /// <summary>Classifies a top-level worksheet child other than <c>sheetData</c>.</summary>
    public static ContentKind Classify(XElement content)
    {
        ArgumentNullException.ThrowIfNull(content);
        if (content.Name.Namespace == Mc && content.Name.LocalName == "AlternateContent")
        {
            // Excel wraps form controls and OLE objects this way; their anchors must be inside.
            return content.Elements().All(branch =>
                    branch.Name.Namespace == Mc && branch.Name.LocalName is "Choice" or "Fallback" &&
                    branch.Elements().All(child => child.Name == Main + "controls" || child.Name == Main + "oleObjects"))
                ? ContentKind.RequiredInside
                : ContentKind.Unsupported;
        }

        if (content.Name.Namespace != Main)
        {
            return ContentKind.Unsupported;
        }

        return content.Name.LocalName switch
        {
            "dimension" => ContentKind.Dimension,
            "mergeCells" or "hyperlinks" or "dataValidations" or "cellWatches" => ContentKind.Filtered,
            "conditionalFormatting" => ContentKind.WholeByPosition,
            "autoFilter" or "sortState" or "scenarios" or "controls" or "oleObjects" => ContentKind.RequiredInside,
            "extLst" => ContentKind.Extensions,
            { } name when PositionFree.Contains(name) => ContentKind.PositionFree,
            _ => ContentKind.Unsupported,
        };
    }

    /// <summary>Classifies one <c>ext</c> of a limited worksheet's extension list by what it holds.</summary>
    public static ContentKind ClassifyExtension(XElement extension)
    {
        ArgumentNullException.ThrowIfNull(extension);
        XElement[] children = [.. extension.Elements()];
        if (children.Length != 1 || children[0].Name.Namespace != X14)
        {
            return ContentKind.Unsupported;
        }

        return children[0].Name.LocalName switch
        {
            "conditionalFormattings" or "dataValidations" => ContentKind.Filtered,
            "sparklineGroups" => ContentKind.RequiredInside,
            "protectedRanges" or "ignoredErrors" => ContentKind.PositionFree,
            _ => ContentKind.Unsupported,
        };
    }

    /// <summary>The items of a filtered list: merged cells, hyperlinks, validations, cell watches, or x14 formats and validations.</summary>
    public static IEnumerable<XElement> Items(XElement list)
    {
        ArgumentNullException.ThrowIfNull(list);
        return list.Name.Namespace == X14
            ? list.Elements().Where(item => item.Name.Namespace == X14 && item.Name.LocalName is "conditionalFormatting" or "dataValidation")
            : list.Elements().Where(item => item.Name.Namespace == Main && item.Name.LocalName is "mergeCell" or "hyperlink" or "dataValidation" or "cellWatch");
    }

    /// <summary>
    /// The cells an item of a filtered list, or a conditional format, applies to.
    /// </summary>
    /// <exception cref="ExtractFailureException">The position cannot be read.</exception>
    public static IReadOnlyList<CellArea> ItemAreas(XElement item, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(item);
        string? text = item.Name.LocalName switch
        {
            "mergeCell" or "hyperlink" => (string?)item.Attribute("ref"),
            "cellWatch" => (string?)item.Attribute("r"),
            _ when item.Name.Namespace == X14 => item.Element(Xm + "sqref")?.Value,
            _ => (string?)item.Attribute("sqref"),
        };

        return CellArea.TryParseList(text, out IReadOnlyList<CellArea>? areas)
            ? areas
            : throw ExtractFailureException.Unsupported(
                $"Sheet '{sheetName}' has a {Describe(item)} at '{text}', which is not a position this tool can read.");
    }

    /// <summary>
    /// The areas content that must lie inside the range covers: an auto filter's or sort state's
    /// range, a scenario's input and result cells, a sparkline's cell, and the anchor of a control
    /// or OLE object.
    /// </summary>
    /// <exception cref="ExtractFailureException">A position cannot be read.</exception>
    public static IEnumerable<(string What, CellArea Area)> RequiredAreas(XElement content, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(content);
        switch (content.Name.LocalName)
        {
            case "autoFilter" or "sortState":
                yield return (Describe(content), ParseArea(content, (string?)content.Attribute("ref"), sheetName));
                break;

            case "scenarios":
                if ((string?)content.Attribute("sqref") is { } results)
                {
                    foreach (CellArea area in ParseList(content, results, sheetName))
                    {
                        yield return ("scenario result", area);
                    }
                }

                foreach (XElement input in content.Descendants(Main + "inputCells"))
                {
                    yield return ("scenario input cell", ParseArea(input, (string?)input.Attribute("r"), sheetName));
                }

                break;

            case "sparklineGroups":
                foreach (XElement sparkline in content.Descendants(X14 + "sparkline"))
                {
                    foreach (CellArea area in ParseList(sparkline, sparkline.Element(Xm + "sqref")?.Value, sheetName))
                    {
                        yield return ("sparkline", area);
                    }
                }

                break;

            default:
                // controls, oleObjects, or the mc:AlternateContent around them. A control or object
                // without an anchor is placed by its legacy drawing shape, which CheckParts reads.
                foreach (XElement anchor in content.Descendants(Main + "anchor"))
                {
                    yield return ("control or OLE object", AnchorArea(anchor.Element(Main + "from"), anchor.Element(Main + "to"), sheetName));
                }

                break;
        }
    }

    /// <summary>
    /// Applies the kept range to a top-level worksheet child other than <c>sheetData</c>, changing
    /// it in place.
    /// </summary>
    /// <param name="content">The child, read from the worksheet.</param>
    /// <param name="range">The sheet's kept range.</param>
    /// <param name="sheetName">The sheet, for failure messages.</param>
    /// <param name="keptExtent">The extent of the cells that remain; null when none does.</param>
    /// <param name="hyperlinks">Collects the relationships of kept and dropped hyperlinks.</param>
    /// <returns>The child to write, or null when it is dropped whole.</returns>
    /// <exception cref="ExtractFailureException">Content crosses the range's edge, lies outside it where it must be inside, or is not classified.</exception>
    public static XElement? Apply(XElement content, CellArea range, string sheetName, CellArea? keptExtent, HyperlinkRelationships hyperlinks)
    {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(range);
        ArgumentNullException.ThrowIfNull(hyperlinks);
        switch (Classify(content))
        {
            case ContentKind.PositionFree:
                return content;

            case ContentKind.Dimension:
                content.SetAttributeValue("ref", DimensionText(keptExtent));
                return content;

            case ContentKind.Filtered:
                return Filter(content, range, sheetName, hyperlinks) ? content : null;

            case ContentKind.WholeByPosition:
                return Judge(content, ItemAreas(content, sheetName), range, sheetName) ? content : null;

            case ContentKind.RequiredInside:
                RequireInside(content, range, sheetName);
                return content;

            case ContentKind.Extensions:
                foreach (XElement extension in content.Elements().ToArray())
                {
                    switch (ClassifyExtension(extension))
                    {
                        case ContentKind.PositionFree:
                            break;
                        case ContentKind.Filtered:
                            if (!Filter(extension.Elements().Single(), range, sheetName, hyperlinks))
                            {
                                OpenXmlPartXml.RemoveWithLeadingWhitespace(extension);
                            }

                            break;
                        case ContentKind.RequiredInside:
                            RequireInside(extension.Elements().Single(), range, sheetName);
                            break;
                        default:
                            throw Unsupported(extension.Elements().FirstOrDefault() ?? extension, sheetName);
                    }
                }

                return content.HasElements ? content : null;

            default:
                throw Unsupported(content, sheetName);
        }
    }

    /// <summary>The <c>dimension</c> reference of a sheet whose cells span <paramref name="extent"/>; <c>A1</c> for no cells, as Excel writes.</summary>
    public static string DimensionText(CellArea? extent) =>
        extent is null
            ? "A1"
            : extent.FirstRow == extent.LastRow && extent.FirstColumn == extent.LastColumn
                ? string.Create(CultureInfo.InvariantCulture, $"{CellArea.ColumnName(extent.FirstColumn)}{extent.FirstRow}")
                : extent.ToString();

    /// <summary>
    /// Whether a row's <c>spans</c> hint still holds for the kept range: every span it lists lies
    /// within the range's columns.
    /// </summary>
    public static bool SpansHold(string spans, CellArea range)
    {
        ArgumentNullException.ThrowIfNull(spans);
        ArgumentNullException.ThrowIfNull(range);
        foreach (string span in spans.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            string[] ends = span.Split(':');
            if (ends.Length != 2 ||
                !int.TryParse(ends[0], NumberStyles.None, CultureInfo.InvariantCulture, out int first) ||
                !int.TryParse(ends[1], NumberStyles.None, CultureInfo.InvariantCulture, out int last) ||
                first < range.FirstColumn || last > range.LastColumn)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Fails the file unless every part a limited sheet relates to keeps its positions inside the
    /// range: tables, pivot tables, drawing anchors, legacy drawing shapes, comments, and threaded
    /// comments. A relationship type this class does not classify fails the file too.
    /// </summary>
    /// <exception cref="ExtractFailureException">A position is outside the range or cannot be read.</exception>
    public static void CheckParts(PackagePart sheetPart, CellArea range, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetPart);
        ArgumentNullException.ThrowIfNull(range);
        (HashSet<string> headerFooterDrawings, HashSet<int> anchorlessShapes) = ScanSheet(sheetPart, sheetName);
        HashSet<int> placedShapes = [];
        foreach (PackageRelationship relationship in sheetPart.GetRelationships())
        {
            if (IsPositionFreeRelationship(relationship.RelationshipType))
            {
                continue;
            }

            PackagePart part = RelatedPart(sheetPart, relationship, sheetName);
            switch (relationship.RelationshipType)
            {
                case RelationshipNamespace + "/vmlDrawing" when headerFooterDrawings.Contains(relationship.Id):
                    CheckLegacyDrawing(part, range, sheetName, headerFooter: true);
                    break;

                case RelationshipNamespace + "/vmlDrawing":
                    placedShapes.UnionWith(CheckLegacyDrawing(part, range, sheetName, headerFooter: false));
                    break;

                case RelationshipNamespace + "/table":
                    XElement table = Load(part);
                    RequireInside("table", ParseArea(table, (string?)table.Attribute("ref"), sheetName), range, sheetName);
                    break;

                case RelationshipNamespace + "/pivotTable":
                    RequireInside("pivot table", PivotTableArea(Load(part), sheetName), range, sheetName);
                    break;

                case RelationshipNamespace + "/comments":
                    foreach (XElement comment in Load(part).Descendants(Main + "comment"))
                    {
                        RequireInside("comment", ParseArea(comment, (string?)comment.Attribute("ref"), sheetName), range, sheetName);
                    }

                    break;

                default:
                    if (!CheckDrawingPart(relationship.RelationshipType, part, range, sheetName))
                    {
                        throw UnplacedPart(sheetName, part.Uri, relationship.RelationshipType);
                    }

                    break;
            }
        }

        // A control or OLE object without an anchor is placed by its own legacy drawing shape,
        // which the loop above checked; another shape inside the range does not place it.
        anchorlessShapes.ExceptWith(placedShapes);
        if (anchorlessShapes.Count > 0)
        {
            throw ExtractFailureException.Unsupported(
                $"Sheet '{sheetName}' has a control or OLE object (shape {anchorlessShapes.Min()}) with neither an anchor nor a legacy drawing shape that places it.");
        }
    }

    /// <summary>Gets a value indicating whether a worksheet relationship's target holds no cell position of its own.</summary>
    public static bool IsPositionFreeRelationship(string relationshipType) => PositionFreeRelationships.Contains(relationshipType);

    /// <summary>
    /// Checks a part whose markup is the same in every format: a drawing, a legacy drawing, or
    /// threaded comments.
    /// </summary>
    /// <returns>False when the relationship is of another type, which the caller must place.</returns>
    /// <exception cref="ExtractFailureException">A position is outside the range or cannot be read.</exception>
    public static bool CheckDrawingPart(string relationshipType, PackagePart part, CellArea range, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(part);
        ArgumentNullException.ThrowIfNull(range);
        switch (relationshipType)
        {
            case RelationshipNamespace + "/drawing":
                CheckDrawing(Load(part), range, sheetName);
                return true;

            case RelationshipNamespace + "/vmlDrawing":
                CheckLegacyDrawing(part, range, sheetName, headerFooter: false);
                return true;

            case ThreadedCommentRelationship:
                foreach (XElement comment in Load(part).Descendants(XName.Get("threadedComment", ThreadedCommentsNamespace)))
                {
                    RequireInside("threaded comment", ParseArea(comment, (string?)comment.Attribute("ref"), sheetName), range, sheetName);
                }

                return true;

            default:
                return false;
        }
    }

    /// <summary>The internal part a limited sheet's relationship targets.</summary>
    /// <exception cref="ExtractFailureException">The target is external or missing, so its positions cannot be read.</exception>
    public static PackagePart RelatedPart(PackagePart sheetPart, PackageRelationship relationship, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetPart);
        ArgumentNullException.ThrowIfNull(relationship);
        return relationship.TargetMode == TargetMode.Internal &&
            sheetPart.Package.PartExists(PackUriHelper.ResolvePartUri(sheetPart.Uri, relationship.TargetUri))
                ? sheetPart.Package.GetPart(PackUriHelper.ResolvePartUri(sheetPart.Uri, relationship.TargetUri))
                : throw UnplacedPart(sheetName, relationship.TargetUri, relationship.RelationshipType);
    }

    /// <summary>The failure for a related part this tool cannot place within a kept range.</summary>
    public static ExtractFailureException UnplacedPart(string sheetName, Uri target, string relationshipType) =>
        ExtractFailureException.Unsupported(
            $"Sheet '{sheetName}' relates to '{target}' ({relationshipType}), which this tool cannot place within its kept range.");

    /// <summary>Fails the file unless <paramref name="area"/> is fully inside the range.</summary>
    /// <exception cref="ExtractFailureException">It is not.</exception>
    public static void RequireInside(string what, CellArea area, CellArea range, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(area);
        ArgumentNullException.ThrowIfNull(range);
        if (!range.Contains(area))
        {
            throw ExtractFailureException.Unsupported(
                $"Sheet '{sheetName}' has a {what} at {area} that is not fully inside its kept range {range}.");
        }
    }

    /// <summary>Whether a position is fully inside (true), wholly outside (false), or fails as crossing the edge.</summary>
    /// <exception cref="ExtractFailureException">The areas cross the range's edge.</exception>
    public static bool Judge(XElement item, IReadOnlyList<CellArea> areas, CellArea range, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(item);
        return Judge(Describe(item), areas, range, sheetName);
    }

    /// <summary>Whether a position is fully inside (true), wholly outside (false), or fails as crossing the edge.</summary>
    /// <param name="what">What the position belongs to, for the failure message.</param>
    /// <exception cref="ExtractFailureException">The areas cross the range's edge.</exception>
    public static bool Judge(string what, IReadOnlyList<CellArea> areas, CellArea range, string sheetName)
    {
        ArgumentNullException.ThrowIfNull(areas);
        ArgumentNullException.ThrowIfNull(range);
        if (areas.All(range.Contains))
        {
            return true;
        }

        if (!areas.Any(range.Intersects))
        {
            return false;
        }

        throw ExtractFailureException.Unsupported(
            $"Sheet '{sheetName}' has a {what} at '{string.Join(' ', areas)}' that crosses the edge of its kept range {range}.");
    }

    /// <summary>
    /// Gets a value indicating whether a data table lies inside the range: its result cells, the
    /// row above and the column left of them, which hold the formulas it substitutes into and the
    /// values it substitutes, and its input cells.
    /// </summary>
    /// <remarks>
    /// The design names the result range and the input cells. The header row and column are
    /// required too: a data table whose formulas or substituted values were deleted would
    /// recalculate from blanks.
    /// </remarks>
    public static bool DataTableInside(XElement formula, CellArea range)
    {
        ArgumentNullException.ThrowIfNull(formula);
        ArgumentNullException.ThrowIfNull(range);
        List<CellArea> inputs = [];
        foreach (string input in DataTableInputs)
        {
            if ((string?)formula.Attribute(input) is { } text)
            {
                if (!CellArea.TryParse(text, out CellArea? cell))
                {
                    return false;
                }

                inputs.Add(cell);
            }
        }

        return CellArea.TryParse((string?)formula.Attribute("ref"), out CellArea? results) && DataTableInside(results, inputs, range);
    }

    /// <summary>
    /// Gets a value indicating whether a data table with these result cells and input cells lies
    /// inside the range, by the rule of <see cref="DataTableInside(XElement, CellArea)"/>.
    /// </summary>
    public static bool DataTableInside(CellArea results, IEnumerable<CellArea> inputs, CellArea range)
    {
        ArgumentNullException.ThrowIfNull(results);
        ArgumentNullException.ThrowIfNull(inputs);
        ArgumentNullException.ThrowIfNull(range);
        return results.FirstRow > 1 && results.FirstColumn > 1 &&
            range.Contains(new CellArea(results.FirstRow - 1, results.FirstColumn - 1, results.LastRow, results.LastColumn)) &&
            inputs.All(range.Contains);
    }

    /// <summary>Gets a value indicating whether every area lies wholly outside the range.</summary>
    public static bool IsWhollyOutside(IReadOnlyList<CellArea> areas, CellArea range) => !areas.Any(range.Intersects);

    // Keeps the items inside, drops those wholly outside, and fails on one that crosses. Returns
    // whether any item is left; a count attribute follows the items.
    private static bool Filter(XElement list, CellArea range, string sheetName, HyperlinkRelationships hyperlinks)
    {
        foreach (XElement item in Items(list).ToArray())
        {
            bool kept = Judge(item, ItemAreas(item, sheetName), range, sheetName);
            if (item.Name == Main + "hyperlink" && (string?)item.Attribute(RelationshipId) is { Length: > 0 } id)
            {
                (kept ? hyperlinks.Kept : hyperlinks.Dropped).Add(id);
            }

            if (!kept)
            {
                OpenXmlPartXml.RemoveWithLeadingWhitespace(item);
            }
        }

        int left = Items(list).Count();
        if (list.Attribute("count") is not null)
        {
            list.SetAttributeValue("count", left.ToString(CultureInfo.InvariantCulture));
        }

        return left > 0;
    }

    private static void RequireInside(XElement content, CellArea range, string sheetName)
    {
        foreach ((string what, CellArea area) in RequiredAreas(content, sheetName))
        {
            RequireInside(what, area, range, sheetName);
        }
    }

    // A pivot table's page fields sit above its body, one blank row apart, two cells wide each with
    // a gap column between groups. The area is widened to cover them, which only fails more. In
    // the classic layout (gridDropZones, the .xlsx form of a clear fNewDropZones in .xlsb) a pivot
    // table without page fields still has a page row two rows above its body ([MS-XLSB] 2.2.5.3.8.1).
    private static CellArea PivotTableArea(XElement pivotTable, string sheetName)
    {
        XElement location = pivotTable.Element(Main + "location") ??
            throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has a pivot table without a location.");
        CellArea body = ParseArea(location, (string?)location.Attribute("ref"), sheetName);
        int pageRows = (int?)location.Attribute("rowPageCount") ?? 0;
        int pageColumns = (int?)location.Attribute("colPageCount") ?? 0;
        bool pageFields = pageRows > 0 || pageColumns > 0;
        if (!pageFields && !((bool?)pivotTable.Attribute("gridDropZones") ?? false))
        {
            return body;
        }

        return new CellArea(
            Math.Max(1, body.FirstRow - Math.Max(pageRows, 1) - 1),
            body.FirstColumn,
            body.LastRow,
            pageFields ? Math.Min(CellArea.MaximumColumn, Math.Max(body.LastColumn, body.FirstColumn + (3 * Math.Max(pageColumns, 1)))) : body.LastColumn);
    }

    // A two-cell anchor names its corner cells. A one-cell anchor's size and an absolute anchor's
    // position are in EMUs, which depend on column widths and row heights, so they fail.
    private static void CheckDrawing(XElement drawing, CellArea range, string sheetName)
    {
        foreach (XElement anchor in drawing.Descendants().Where(element => element.Name.Namespace == SpreadsheetDrawingNamespace))
        {
            switch (anchor.Name.LocalName)
            {
                case "twoCellAnchor":
                    XNamespace xdr = SpreadsheetDrawingNamespace;
                    RequireInside("drawing object", AnchorArea(anchor.Element(xdr + "from"), anchor.Element(xdr + "to"), sheetName), range, sheetName);
                    break;
                case "oneCellAnchor" or "absoluteAnchor":
                    throw ExtractFailureException.Unsupported(
                        $"Sheet '{sheetName}' has a drawing object with a {anchor.Name.LocalName}, whose cells this tool cannot tell.");
            }
        }
    }

    // HeaderFooter: the relationship ids the worksheet's legacyDrawingHF elements name and no
    // legacyDrawing element shares. That legacy drawing holds the header and footer pictures,
    // which are placed on the printed page, not on cells. AnchorlessShapes: the shape ids of the
    // controls and OLE objects with no anchor in any of their forms (an mc:AlternateContent choice
    // or fallback), which only a legacy drawing shape can place.
    private static (HashSet<string> HeaderFooter, HashSet<int> AnchorlessShapes) ScanSheet(PackagePart sheetPart, string sheetName)
    {
        HashSet<string> ids = new(StringComparer.Ordinal);
        HashSet<string> cellDrawings = new(StringComparer.Ordinal);
        HashSet<int> anchorless = [];
        HashSet<int> anchored = [];
        using Stream stream = sheetPart.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        reader.MoveToContent();
        if (!reader.Read())
        {
            return (ids, anchorless);
        }

        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1)
            {
                reader.Read();
            }
            else if (reader.LocalName is "legacyDrawingHF" or "legacyDrawing" && reader.NamespaceURI == Main.NamespaceName)
            {
                if (reader.GetAttribute("id", RelationshipNamespace) is { Length: > 0 } id)
                {
                    (reader.LocalName == "legacyDrawing" ? cellDrawings : ids).Add(id);
                }

                reader.Skip();
            }
            else if (reader.LocalName is "controls" or "oleObjects" or "AlternateContent")
            {
                foreach (XElement item in ((XElement)XNode.ReadFrom(reader)).DescendantsAndSelf()
                    .Where(element => element.Name == Main + "control" || element.Name == Main + "oleObject"))
                {
                    if (int.TryParse((string?)item.Attribute("shapeId"), NumberStyles.None, CultureInfo.InvariantCulture, out int shape))
                    {
                        (item.Descendants(Main + "anchor").Any() ? anchored : anchorless).Add(shape);
                    }
                    else if (!item.Descendants(Main + "anchor").Any())
                    {
                        throw ExtractFailureException.Unsupported(
                            $"Sheet '{sheetName}' has a control or OLE object with neither an anchor nor a readable shape id.");
                    }
                }
            }
            else
            {
                reader.Skip();
            }
        }

        ids.ExceptWith(cellDrawings);
        anchorless.ExceptWith(anchored);
        return (ids, anchorless);
    }

    // A note is placed by its cell; any other shape (a form control) by its anchor, which lists
    // left column, offset, top row, offset, right column, offset, bottom row, offset, zero-based.
    // A shape without client data has no cell position this tool can read, so it fails, except a
    // header or footer picture in the drawing legacyDrawingHF names: Excel writes those without
    // client data, with the shape id naming the page position (LH, CF, RHFIRST, CFEVEN, ...).
    // Any shape there with client data is still placed by it. Returns the shape numbers (the n of
    // _x0000_sn in o:spid or id) of the shapes other than notes, each of which is inside.
    private static HashSet<int> CheckLegacyDrawing(PackagePart part, CellArea range, string sheetName, bool headerFooter)
    {
        HashSet<int> placed = [];
        XElement drawing;
        try
        {
            drawing = Load(part);
        }
        catch (XmlException exception)
        {
            throw ExtractFailureException.Unsupported(
                $"Sheet '{sheetName}' has a legacy drawing in markup this tool cannot read, so its shapes cannot be placed: {exception.Message}");
        }

        XNamespace x = VmlExcelNamespace;
        foreach (XElement shape in drawing.Descendants().Where(element =>
            element.Name.Namespace == VmlNamespace &&
            element.Name.LocalName is "shape" or "rect" or "roundrect" or "oval" or "line" or "polyline" or "arc" or "curve" or "image"))
        {
            XElement? clientData = shape.Element(x + "ClientData");
            if (clientData is null && headerFooter && IsHeaderFooterShapeId((string?)shape.Attribute("id")))
            {
                continue;
            }

            XElement data = clientData ??
                throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has a legacy drawing shape that is not placed on its cells.");
            if (string.Equals((string?)data.Attribute("ObjectType"), "Note", StringComparison.OrdinalIgnoreCase))
            {
                int? row = (int?)data.Element(x + "Row");
                int? column = (int?)data.Element(x + "Column");
                if (row is not int noteRow || column is not int noteColumn || !InSheet(noteRow, noteColumn))
                {
                    throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has a comment shape without a readable cell.");
                }

                RequireInside("comment", CellArea.Cell(noteRow + 1, noteColumn + 1), range, sheetName);
                continue;
            }

            int[] anchor = [.. (data.Element(x + "Anchor")?.Value ?? string.Empty)
                .Split(',')
                .Select(value => int.TryParse(value.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int parsed) ? parsed : -1)];
            if (anchor.Length != 8 || anchor.Any(value => value < 0) || !InSheet(anchor[2], anchor[0]) || !InSheet(anchor[6], anchor[4]) ||
                anchor[2] > anchor[6] || anchor[0] > anchor[4])
            {
                throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has a legacy drawing shape without a readable anchor.");
            }

            RequireInside("control", new CellArea(anchor[2] + 1, anchor[0] + 1, anchor[6] + 1, anchor[4] + 1), range, sheetName);
            foreach (string? id in new[] { (string?)shape.Attribute(XName.Get("spid", VmlOfficeNamespace)), (string?)shape.Attribute("id") })
            {
                if (id is not null && id.StartsWith("_x0000_s", StringComparison.Ordinal) &&
                    int.TryParse(id.AsSpan(8), NumberStyles.None, CultureInfo.InvariantCulture, out int number))
                {
                    placed.Add(number);
                }
            }
        }

        return placed;
    }

    // L, C, or R; H or F; and nothing, FIRST, or EVEN for the first-page and even-page variants.
    private static bool IsHeaderFooterShapeId(string? id) =>
        id is { Length: >= 2 } &&
        id[0] is 'L' or 'C' or 'R' &&
        id[1] is 'H' or 'F' &&
        id[2..] is "" or "FIRST" or "EVEN";

    // A from/to pair of zero-based column and row elements, in whichever namespace the anchor uses.
    private static CellArea AnchorArea(XElement? from, XElement? to, string sheetName)
    {
        static int? Coordinate(XElement? corner, string name) =>
            corner?.Elements().FirstOrDefault(element => element.Name.LocalName == name) is { } value &&
            int.TryParse(value.Value, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed)
                ? parsed
                : null;

        if (Coordinate(from, "row") is int firstRow && Coordinate(from, "col") is int firstColumn &&
            Coordinate(to, "row") is int lastRow && Coordinate(to, "col") is int lastColumn &&
            InSheet(firstRow, firstColumn) && InSheet(lastRow, lastColumn) && firstRow <= lastRow && firstColumn <= lastColumn)
        {
            return new CellArea(firstRow + 1, firstColumn + 1, lastRow + 1, lastColumn + 1);
        }

        throw ExtractFailureException.Unsupported($"Sheet '{sheetName}' has an object anchor whose cells cannot be read.");
    }

    private static bool InSheet(int zeroBasedRow, int zeroBasedColumn) =>
        zeroBasedRow >= 0 && zeroBasedRow < CellArea.MaximumRow && zeroBasedColumn >= 0 && zeroBasedColumn < CellArea.MaximumColumn;

    private static CellArea ParseArea(XElement owner, string? text, string sheetName) =>
        CellArea.TryParse(text, out CellArea? area)
            ? area
            : throw ExtractFailureException.Unsupported(
                $"Sheet '{sheetName}' has a {Describe(owner)} at '{text}', which is not a position this tool can read.");

    private static IReadOnlyList<CellArea> ParseList(XElement owner, string? text, string sheetName) =>
        CellArea.TryParseList(text, out IReadOnlyList<CellArea>? areas)
            ? areas
            : throw ExtractFailureException.Unsupported(
                $"Sheet '{sheetName}' has a {Describe(owner)} at '{text}', which is not a position this tool can read.");

    private static ExtractFailureException Unsupported(XElement content, string sheetName) =>
        ExtractFailureException.Unsupported(
            $"Sheet '{sheetName}' has '{content.Name.LocalName}' content, which this tool does not keep within a range.");

    private static string Describe(XElement element) =>
        element.Name.LocalName switch
        {
            "mergeCell" => "merged cell",
            "hyperlink" => "hyperlink",
            "conditionalFormatting" => "conditional format",
            "dataValidation" => "data validation",
            "cellWatch" => "cell watch",
            "autoFilter" => "auto filter",
            "sortState" => "sort state",
            "inputCells" or "scenarios" => "scenario",
            "sparkline" => "sparkline",
            "table" => "table",
            "location" => "pivot table",
            "comment" or "threadedComment" => "comment",
            { } name => name,
        };

    private static XElement Load(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        return XDocument.Load(reader).Root ?? throw new InvalidDataException($"Part '{part.Uri}' has no root element.");
    }

    /// <summary>The hyperlink relationships of a limited sheet that are kept and dropped with their elements.</summary>
    internal sealed class HyperlinkRelationships
    {
        public HashSet<string> Kept { get; } = new(StringComparer.Ordinal);

        public HashSet<string> Dropped { get; } = new(StringComparer.Ordinal);

        /// <summary>Gets the relationships no kept hyperlink uses any more.</summary>
        public IEnumerable<string> ToDelete => Dropped.Where(id => !Kept.Contains(id));
    }
}
