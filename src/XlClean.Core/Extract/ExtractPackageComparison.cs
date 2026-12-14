namespace XlClean.Core.Extract;

using System.IO.Packaging;

/// <summary>
/// The package half of extract verification, shared by both formats: the output is the source
/// package without an explicit set of relationships the extraction may remove and the parts only
/// they reached, and only the parts the extraction rewrites changed.
/// </summary>
/// <remarks>
/// The check runs from the source side as well as the output side, so a part or relationship the
/// transform dropped by mistake (a kept VBA project, the document properties, a kept sheet's
/// drawing) fails even though nothing in the output refers to it any more. That a removed VBA
/// project is really gone is <see cref="ExtractVbaProject.Verify"/>'s check.
/// </remarks>
internal static class ExtractPackageComparison
{
    /// <summary>
    /// The relationships an extraction may remove: the thumbnail; the workbook's relationships to
    /// removed sheets, external links, the calculation chain, and volatile dependencies; the
    /// workbook's relationships to pivot caches that no kept pivot table uses and whose source is
    /// a range, table, or name of this workbook; and, unless the project is kept, the workbook's
    /// relationship to its VBA project.
    /// </summary>
    /// <param name="source">The source package.</param>
    /// <param name="workbookPart">The source workbook part.</param>
    /// <param name="removedSheetRelationshipIds">The workbook relationship ids of the removed sheets.</param>
    /// <param name="keptSheetParts">The source parts of the kept worksheets.</param>
    /// <param name="hasWorkbookSource">Whether a pivot cache definition part may be deleted when unused.</param>
    /// <param name="keepVbaProject">Whether the VBA project was to be kept.</param>
    public static HashSet<(Uri Source, string Id)> RemovableRelationships(
        Package source,
        PackagePart workbookPart,
        IEnumerable<string> removedSheetRelationshipIds,
        IEnumerable<PackagePart> keptSheetParts,
        Func<PackagePart, bool> hasWorkbookSource,
        bool keepVbaProject)
    {
        HashSet<(Uri Source, string Id)> removable = [];
        if (!keepVbaProject)
        {
            removable.UnionWith(ExtractVbaProject.ProjectRelationships(workbookPart));
        }

        foreach (PackageRelationship thumbnail in source.GetRelationshipsByType(SheetExtractionEngine.ThumbnailRelationship))
        {
            removable.Add((OpenXmlExtractWorkbook.PackageRoot, thumbnail.Id));
        }

        foreach (string id in removedSheetRelationshipIds)
        {
            removable.Add((workbookPart.Uri, id));
        }

        foreach (string type in new[]
        {
            OpenXmlExtractWorkbook.ExternalLinkRelationship,
            OpenXmlExtractWorkbook.CalculationChainRelationship,
            OpenXmlExtractWorkbook.VolatileDependenciesRelationship,
        })
        {
            foreach (PackageRelationship relationship in workbookPart.GetRelationshipsByType(type))
            {
                removable.Add((workbookPart.Uri, relationship.Id));
            }
        }

        HashSet<Uri> usedCaches = [];
        foreach (PackagePart sheet in keptSheetParts)
        {
            foreach (PackagePart pivotTable in RelatedParts(sheet, OpenXmlExtractWorkbook.PivotTableRelationship))
            {
                usedCaches.UnionWith(RelatedParts(pivotTable, OpenXmlExtractWorkbook.PivotCacheDefinitionRelationship).Select(cache => cache.Uri));
            }
        }

        foreach (PackageRelationship relationship in workbookPart.GetRelationshipsByType(OpenXmlExtractWorkbook.PivotCacheDefinitionRelationship))
        {
            if (relationship.TargetMode != TargetMode.Internal)
            {
                continue;
            }

            Uri target = PackUriHelper.ResolvePartUri(workbookPart.Uri, relationship.TargetUri);
            if (!usedCaches.Contains(target) && source.PartExists(target) && hasWorkbookSource(source.GetPart(target)))
            {
                removable.Add((workbookPart.Uri, relationship.Id));
            }
        }

        return removable;
    }

    /// <summary>
    /// Compares the two packages: every source relationship survives unless it is removable, no
    /// relationship is added or changed, every source part survives unless only removable
    /// relationships reached it, no part is added, and every part outside
    /// <paramref name="rewritten"/> is byte-identical.
    /// </summary>
    public static void Compare(
        Package source,
        Package output,
        IReadOnlySet<Uri> rewritten,
        IReadOnlySet<(Uri Source, string Id)> removable)
    {
        Uri root = OpenXmlExtractWorkbook.PackageRoot;
        CompareRelationships("the package", root, source.GetRelationships(), output.GetRelationships(), removable);

        HashSet<Uri> sourceReachable = OpenXmlExtractWorkbook.ReachableParts(source);
        HashSet<Uri> required = OpenXmlExtractWorkbook.ReachableParts(source, removable);
        foreach (PackagePart sourcePart in source.GetParts())
        {
            if (PackUriHelper.IsRelationshipPartUri(sourcePart.Uri))
            {
                continue;
            }

            // A part no relationship reached in the source is not the extraction's to delete.
            bool mayGo = sourceReachable.Contains(sourcePart.Uri) && !required.Contains(sourcePart.Uri);
            if (!mayGo && !output.PartExists(sourcePart.Uri))
            {
                throw new ExtractVerificationException($"Part '{sourcePart.Uri}' was removed.");
            }
        }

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

            CompareRelationships($"part '{outputPart.Uri}'", outputPart.Uri, sourcePart.GetRelationships(), outputPart.GetRelationships(), removable);

            if (!rewritten.Contains(outputPart.Uri) && !SameBytes(sourcePart, outputPart))
            {
                throw new ExtractVerificationException($"Part '{outputPart.Uri}' changed.");
            }

            if (!outputReachable.Contains(outputPart.Uri) && sourceReachable.Contains(outputPart.Uri))
            {
                throw new ExtractVerificationException($"Part '{outputPart.Uri}' is left behind with nothing referring to it.");
            }

            RequireTargets(source, output, $"part '{outputPart.Uri}'", outputPart.Uri, outputPart.GetRelationships());
        }

        RequireTargets(source, output, "the package", root, output.GetRelationships());
    }

    /// <summary>
    /// A part the extraction may delete must lose its relationship too: a kept relationship
    /// whose target existed in the source has to find it in the output.
    /// </summary>
    private static void RequireTargets(
        Package source,
        Package output,
        string owner,
        Uri ownerUri,
        PackageRelationshipCollection relationships)
    {
        foreach (PackageRelationship relationship in relationships)
        {
            if (relationship.TargetMode != TargetMode.Internal)
            {
                continue;
            }

            Uri target = PackUriHelper.ResolvePartUri(ownerUri, relationship.TargetUri);
            if (source.PartExists(target) && !output.PartExists(target))
            {
                throw new ExtractVerificationException(
                    $"The relationships of {owner} keep '{relationship.Id}', whose target '{target}' was removed.");
            }
        }
    }

    /// <summary>The extended-properties part, whose sheet-title list the extraction drops.</summary>
    public static Uri? ExtendedPropertiesUri(Package package) =>
        package.GetRelationshipsByType(OpenXmlExtractWorkbook.ExtendedPropertiesRelationship)
            .Where(relationship => relationship.TargetMode == TargetMode.Internal)
            .Select(relationship => PackUriHelper.ResolvePartUri(OpenXmlExtractWorkbook.PackageRoot, relationship.TargetUri))
            .FirstOrDefault();

    public static bool SameBytes(PackagePart source, PackagePart output)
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

    private static void CompareRelationships(
        string owner,
        Uri sourceUri,
        PackageRelationshipCollection source,
        PackageRelationshipCollection output,
        IReadOnlySet<(Uri Source, string Id)> removable)
    {
        static string Describe(PackageRelationship relationship) =>
            $"{relationship.Id}|{relationship.RelationshipType}|{relationship.TargetUri.OriginalString}|{relationship.TargetMode}";

        HashSet<string> expected = [.. source.Select(Describe)];
        HashSet<string> actual = [.. output.Select(Describe)];
        if (!actual.IsSubsetOf(expected))
        {
            throw new ExtractVerificationException($"The relationships of {owner} changed.");
        }

        foreach (PackageRelationship relationship in source)
        {
            if (!removable.Contains((sourceUri, relationship.Id)) && !actual.Contains(Describe(relationship)))
            {
                throw new ExtractVerificationException(
                    $"The relationships of {owner} lost '{relationship.Id}' ({relationship.RelationshipType}), which the extraction does not remove.");
            }
        }
    }

    private static IEnumerable<PackagePart> RelatedParts(PackagePart part, string relationshipType)
    {
        foreach (PackageRelationship relationship in part.GetRelationshipsByType(relationshipType))
        {
            if (relationship.TargetMode != TargetMode.Internal)
            {
                continue;
            }

            Uri target = PackUriHelper.ResolvePartUri(part.Uri, relationship.TargetUri);
            if (part.Package.PartExists(target))
            {
                yield return part.Package.GetPart(target);
            }
        }
    }
}
