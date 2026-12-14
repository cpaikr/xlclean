namespace XlClean.Core;

using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.Packaging;
using System.Xml;
using System.Xml.Linq;

/// <summary>Removes document metadata shared by XML and binary Excel packages.</summary>
internal static class MetadataCleaner
{
    private const string PropertiesType = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";

    public static IReadOnlyList<string> Clean(string path)
    {
        using Package package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite);
        return Clean(package);
    }

    internal static IReadOnlyList<string> Clean(Package package)
    {
        PackagePart[] parts = [.. package.GetParts().Where(part => !PackUriHelper.IsRelationshipPartUri(part.Uri))];
        HashSet<Uri> removed = [];
        HashSet<Uri> queryProperties = [];
        SortedSet<string> categories = new(StringComparer.Ordinal);
        foreach (PackagePart part in parts)
        {
            string name = part.Uri.OriginalString;
            if (name.Equals("/docProps/custom.xml", StringComparison.OrdinalIgnoreCase) ||
                part.ContentType == "application/vnd.openxmlformats-officedocument.custom-properties+xml")
            {
                removed.Add(part.Uri);
                categories.Add("custom properties");
            }
            else if (name.StartsWith("/xl/webextensions/", StringComparison.OrdinalIgnoreCase) ||
                part.ContentType is "application/vnd.ms-office.webextensiontaskpanes+xml"
                    or "application/vnd.ms-office.webextension+xml")
            {
                removed.Add(part.Uri);
                categories.Add("webextensions");
            }
            else if (name.Equals("/docProps/core.xml", StringComparison.OrdinalIgnoreCase) ||
                part.ContentType == "application/vnd.openxmlformats-package.core-properties+xml")
            {
                RemoveProperties(part, "creator", "lastModifiedBy", categories);
            }
            else if (name.Equals("/docProps/app.xml", StringComparison.OrdinalIgnoreCase) ||
                part.ContentType == "application/vnd.openxmlformats-officedocument.extended-properties+xml")
            {
                RemoveProperties(part, "Company", "Manager", categories);
            }
            else if (name.Equals("/xl/workbook.xml", StringComparison.OrdinalIgnoreCase))
            {
                if (RemovePaths(part))
                {
                    categories.Add("absPath");
                }
            }
            else if (name.StartsWith("/customXml/item", StringComparison.OrdinalIgnoreCase) &&
                name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                part.ContentType != PropertiesType && IsEmptyMashup(part))
            {
                removed.Add(part.Uri);
                categories.Add("empty Power Query");
                foreach (PackageRelationship link in part.GetRelationships())
                {
                    if (link.TargetMode == TargetMode.Internal &&
                        link.RelationshipType.EndsWith("/customXmlProps", StringComparison.Ordinal))
                    {
                        Uri target = PackUriHelper.ResolvePartUri(part.Uri, link.TargetUri);
                        if (package.PartExists(target) && package.GetPart(target).ContentType == PropertiesType)
                        {
                            queryProperties.Add(target);
                        }
                    }
                }
            }
        }

        if (removed.Count > 0)
        {
            // Keep properties referenced by another surviving item. Package.DeletePart removes
            // outgoing relationships and content type overrides, but leaves incoming links.
            Disconnect(package.GetRelationships(), package.DeleteRelationship);
            foreach (PackagePart part in parts.Where(part => !removed.Contains(part.Uri)))
            {
                Disconnect(part.GetRelationships(), part.DeleteRelationship);
            }

            removed.UnionWith(queryProperties);
            foreach (Uri uri in removed)
            {
                package.DeletePart(uri);
            }
        }

        return [.. categories];

        void Disconnect(PackageRelationshipCollection links, Action<string> delete)
        {
            foreach (PackageRelationship link in links.ToArray())
            {
                if (link.TargetMode == TargetMode.Internal)
                {
                    Uri target = PackUriHelper.ResolvePartUri(link.SourceUri, link.TargetUri);
                    queryProperties.Remove(target);
                    if (removed.Contains(target))
                    {
                        delete(link.Id);
                    }
                }
            }
        }
    }

    private static void RemoveProperties(PackagePart part, string first, string second, SortedSet<string> categories)
    {
        XDocument document = OpenXmlPartXml.Load(part);
        XElement[] fields = [.. document.Root!.Elements()
            .Where(element => element.Name.LocalName == first || element.Name.LocalName == second)];
        if (fields.Length > 0)
        {
            categories.UnionWith(fields.Select(field => field.Name.LocalName));
            fields.Remove();
            OpenXmlPartXml.Save(part, document);
        }
    }

    private static bool RemovePaths(PackagePart part)
    {
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XDocument document = OpenXmlPartXml.Load(part);
        XElement[] paths = [.. document.Descendants().Where(element => element.Name.LocalName == "absPath")];
        foreach (XElement path in paths)
        {
            XElement? block = path.Ancestors(mc + "AlternateContent").FirstOrDefault();
            path.Remove();
            if (block is not null && !block.Elements().Elements().Any())
            {
                block.Remove();
            }
        }

        if (paths.Length > 0)
        {
            OpenXmlPartXml.Save(part, document);
        }

        return paths.Length > 0;
    }

    private static bool IsEmptyMashup(PackagePart part)
    {
        try
        {
            using Stream input = part.GetStream(FileMode.Open, FileAccess.Read);
            using XmlReader reader = XmlReader.Create(input, OpenXmlPartXml.ReaderSettings);
            if (!reader.IsStartElement("DataMashup", "http://schemas.microsoft.com/DataMashup"))
            {
                return false;
            }

            // The DataMashup header contains the version, then the length of an embedded ZIP.
            byte[] bytes = Convert.FromBase64String(reader.ReadElementContentAsString());
            if (bytes.Length < 8 || BinaryPrimitives.ReadInt32LittleEndian(bytes) != 0)
            {
                return false;
            }

            int length = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(4));
            if (length <= 0 || length > bytes.Length - 8)
            {
                return false;
            }

            using MemoryStream stream = new(bytes, 8, length, writable: false);
            using ZipArchive archive = new(stream, ZipArchiveMode.Read);
            ZipArchiveEntry[] formulas = [.. archive.Entries.Where(entry =>
                entry.FullName.EndsWith(".m", StringComparison.OrdinalIgnoreCase))];
            if (formulas.Length != 1 || formulas[0].FullName != "Formulas/Section1.m" || formulas[0].Length > 1024)
            {
                return false;
            }

            using StreamReader formula = new(formulas[0].Open());
            return formula.ReadToEnd().Trim() is "" or "section Section1;";
        }
        catch (Exception exception) when (exception is FormatException or InvalidDataException or XmlException)
        {
            // Unknown custom XML or unreadable queries cannot be proven empty.
            return false;
        }
    }
}
