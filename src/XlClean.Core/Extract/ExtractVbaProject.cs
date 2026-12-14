namespace XlClean.Core.Extract;

using System.IO.Packaging;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

/// <summary>
/// What extraction does with the VBA project, the same in both formats: by default the workbook's
/// project relationship goes, so the project part and the signature parts only it reaches go with
/// the unreachable-part cleanup; on request the project stays exactly as it was.
/// </summary>
/// <remarks>
/// <para>
/// The project is not rewritten, so it can name removed sheets and carry code the owner did not
/// mean to share. Its parts are found by relationship, not by name: whatever only the workbook's
/// <c>vbaProject</c> relationship reaches (the project, its signatures) is the project's. A file
/// without a project keeps its extension and workbook content type, which Excel opens as an
/// ordinary macro-enabled workbook. Sheet and workbook code names, XLM macro sheets, and custom UI
/// parts are left as they are.
/// </para>
/// <para>
/// Macro callers on the kept sheets are counted, not changed: drawing shapes, pictures, and charts
/// with an assigned macro (the DrawingML <c>macro</c> attribute in drawings and chart drawings),
/// legacy form controls with one (VML <c>x:FmlaMacro</c>, which Excel writes for every form control
/// in both formats; the worksheet's <c>controlPr macro</c> mirrors it and is not counted again),
/// and ActiveX controls (a kept sheet's <c>control</c> relationships). Content under
/// <c>mc:Fallback</c> repeats its <c>mc:Choice</c> and is skipped. Excel pairs each form control's
/// VML shape with a DrawingML shape whose <c>macro</c> is empty (Excel 16, 2026-12-14), so a form
/// button counts once.
/// </para>
/// <para>
/// Not counted here: cell formulas and defined names that call a function of the project. The
/// taint model freezes those cell formulas (<see cref="ExcelFunctionNames"/>). Legacy toolbars
/// (<c>attachedToolbars.bin</c>) whose buttons call macros are not looked at.
/// </para>
/// </remarks>
internal static partial class ExtractVbaProject
{
    /// <summary>A sheet's relationship to an ActiveX control part, in both formats.</summary>
    public const string ActiveXControlRelationship = OpenXmlExtractWorkbook.RelationshipNamespace + "/control";

    /// <summary>Custom UI parts, related from the package root (Office 2007 and Office 2010 forms).</summary>
    private static readonly string[] CustomUiRelationships =
    [
        "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility",
        "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility",
    ];

    private static readonly string[] CustomUiNamespaces =
    [
        "http://schemas.microsoft.com/office/2006/01/customui",
        "http://schemas.microsoft.com/office/2009/07/customui",
    ];

    private const string DrawingContentType = "application/vnd.openxmlformats-officedocument.drawing+xml";
    private const string ChartShapesContentType = "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml";
    private const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
    private const string SpreadsheetDrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    private const string ChartDrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
    private const string MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string VmlExcelNamespace = "urn:schemas-microsoft-com:office:excel";

    /// <summary>
    /// Removes the project unless <paramref name="keepProject"/>, and returns whether one was
    /// removed and the warnings to add. Call before the unreachable parts are deleted.
    /// </summary>
    /// <param name="keptSheetParts">The kept worksheets' parts, whose macro callers are counted.</param>
    /// <param name="sheetsRemoved">Whether any sheet was removed; a kept project warns only then.</param>
    public static (bool Removed, IReadOnlyList<string> Warnings) Apply(
        Package package,
        PackagePart workbookPart,
        IEnumerable<PackagePart> keptSheetParts,
        bool keepProject,
        bool sheetsRemoved,
        CancellationToken cancellationToken)
    {
        PackageRelationship[] projects = [.. workbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.VbaProjectRelationship)];
        if (projects.Length == 0)
        {
            return (false, []);
        }

        if (keepProject)
        {
            return (false, sheetsRemoved ? [SheetExtractionEngine.VbaProjectKeptWarning()] : []);
        }

        List<string> warnings = [SheetExtractionEngine.VbaProjectRemovedWarning()];
        int callers = CountMacroCallers(package, keptSheetParts, cancellationToken);
        if (callers > 0)
        {
            warnings.Add(SheetExtractionEngine.MacroCallerWarning(callers));
        }

        if (HasCustomUiCallbacks(package))
        {
            warnings.Add(SheetExtractionEngine.CustomUiWarning());
        }

        foreach (PackageRelationship project in projects)
        {
            workbookPart.DeleteRelationship(project.Id);
        }

        return (true, warnings.AsReadOnly());
    }

    /// <summary>The workbook's VBA project relationships, by the workbook part's URI and their id.</summary>
    public static IEnumerable<(Uri Source, string Id)> ProjectRelationships(PackagePart workbookPart) =>
        workbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.VbaProjectRelationship)
            .Select(relationship => (workbookPart.Uri, relationship.Id));

    /// <summary>
    /// Checks the output against the request; call after <see cref="ExtractPackageComparison.Compare"/>.
    /// With <paramref name="keepProject"/> the project relationship is not removable, so the
    /// comparison already requires it and every part it reaches to remain byte-identical. Without
    /// it the comparison allows the relationship to go and fails on any project part left behind
    /// unreferenced; this check adds that the relationship is really gone.
    /// </summary>
    /// <returns>Whether the source had a project that the output no longer has.</returns>
    public static bool Verify(PackagePart sourceWorkbookPart, Package output, bool keepProject)
    {
        if (keepProject || !sourceWorkbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.VbaProjectRelationship).Any())
        {
            return false;
        }

        if (output.PartExists(sourceWorkbookPart.Uri) &&
            output.GetPart(sourceWorkbookPart.Uri).GetRelationshipsByType(OpenXmlExtractWorkbook.VbaProjectRelationship).Any())
        {
            throw new ExtractVerificationException("The VBA project was to be removed, but the workbook still relates to one.");
        }

        return true;
    }

    /// <summary>Counts the shapes and controls on the kept sheets that run macros.</summary>
    internal static int CountMacroCallers(Package package, IEnumerable<PackagePart> keptSheetParts, CancellationToken cancellationToken)
    {
        int callers = 0;
        HashSet<Uri> visited = [];
        foreach (PackagePart sheet in keptSheetParts)
        {
            callers += sheet.GetRelationshipsByType(ActiveXControlRelationship).Count();
            Queue<PackagePart> pending = new([sheet]);
            while (pending.Count > 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                PackagePart part = pending.Dequeue();
                if (!visited.Add(part.Uri))
                {
                    continue;
                }

                callers += part.ContentType switch
                {
                    DrawingContentType or ChartShapesContentType => CountDrawingMacros(part),
                    VmlContentType => CountVmlMacros(part),
                    _ => 0,
                };

                foreach (PackageRelationship relationship in part.GetRelationships())
                {
                    if (relationship.TargetMode != TargetMode.Internal)
                    {
                        continue;
                    }

                    Uri target = PackUriHelper.ResolvePartUri(part.Uri, relationship.TargetUri);
                    if (package.PartExists(target))
                    {
                        pending.Enqueue(package.GetPart(target));
                    }
                }
            }
        }

        return callers;
    }

    /// <summary>Whether a custom UI part names a callback, which only a VBA project can answer.</summary>
    internal static bool HasCustomUiCallbacks(Package package)
    {
        foreach (PackageRelationship relationship in package.GetRelationships()
            .Where(relationship => CustomUiRelationships.Contains(relationship.RelationshipType) && relationship.TargetMode == TargetMode.Internal))
        {
            Uri target = PackUriHelper.ResolvePartUri(OpenXmlExtractWorkbook.PackageRoot, relationship.TargetUri);
            if (!package.PartExists(target))
            {
                continue;
            }

            try
            {
                if (NamesCallback(package.GetPart(target)))
                {
                    return true;
                }
            }
            catch (XmlException)
            {
                // Excel skips a ribbon it cannot read; whether it named callbacks is unknown, so
                // the warning errs on the side of saying so rather than failing the file.
                return true;
            }
        }

        return false;
    }

    private static bool NamesCallback(PackagePart customUi)
    {
        using Stream stream = customUi.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || !CustomUiNamespaces.Contains(reader.NamespaceURI) || !reader.MoveToFirstAttribute())
            {
                continue;
            }

            do
            {
                // [MS-CUSTOMUI]: callbacks are onAction, onChange, onLoad, loadImage, and the get*
                // attributes; every other attribute is a constant.
                if (reader.NamespaceURI.Length == 0 && reader.Value.Length > 0 && IsCallbackAttribute(reader.LocalName))
                {
                    return true;
                }
            }
            while (reader.MoveToNextAttribute());
        }

        return false;
    }

    private static bool IsCallbackAttribute(string name) =>
        name == "loadImage" ||
        (name.Length > 2 && name.StartsWith("on", StringComparison.Ordinal) && char.IsUpper(name[2])) ||
        (name.Length > 3 && name.StartsWith("get", StringComparison.Ordinal) && char.IsUpper(name[3]));

    // Shapes, pictures, connectors, and graphic frames carry the macro they run in a macro
    // attribute, which Excel writes empty for every shape without one.
    private static int CountDrawingMacros(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
        int count = 0;
        reader.MoveToContent();
        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                reader.Read();
                continue;
            }

            if (reader.NamespaceURI == MarkupCompatibilityNamespace && reader.LocalName == "Fallback")
            {
                reader.Skip();
                continue;
            }

            if ((reader.NamespaceURI == SpreadsheetDrawingNamespace || reader.NamespaceURI == ChartDrawingNamespace) &&
                !string.IsNullOrWhiteSpace(reader.GetAttribute("macro")))
            {
                count++;
            }

            reader.Read();
        }

        return count;
    }

    private static int CountVmlMacros(PackagePart part)
    {
        try
        {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using XmlReader reader = XmlReader.Create(stream, OpenXmlPartXml.ScanSettings);
            int count = 0;
            reader.Read();
            while (!reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == VmlExcelNamespace && reader.LocalName == "FmlaMacro")
                {
                    // Reading the content leaves the reader on the node after the element.
                    if (!string.IsNullOrWhiteSpace(reader.ReadElementContentAsString()))
                    {
                        count++;
                    }

                    continue;
                }

                reader.Read();
            }

            return count;
        }
        catch (XmlException)
        {
            // Legacy VML is not always well-formed XML; the macro element has no markup inside.
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using StreamReader text = new(stream, Encoding.UTF8);
            return VmlMacroPattern().Count(text.ReadToEnd());
        }
    }

    [GeneratedRegex(@"<(?:[A-Za-z_][\w.-]*:)?FmlaMacro\s*>\s*[^<\s]", RegexOptions.CultureInvariant)]
    private static partial Regex VmlMacroPattern();
}
