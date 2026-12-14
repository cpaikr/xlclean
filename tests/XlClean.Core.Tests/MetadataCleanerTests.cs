namespace XlClean.Core.Tests;

using System.Buffers.Binary;
using System.IO.Compression;
using System.IO.Packaging;
using System.Xml.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;

[TestClass]
public sealed class MetadataCleanerTests
{
    [TestMethod]
    [DataRow("", true)]
    [DataRow("section Section1;\r\n", true)]
    [DataRow("section Section1; shared Sales = 42;", false)]
    [DataRow("section Section1;", false, true)]
    public void CleanRemovesOnlyEmptyQueryContainers(string formula, bool empty, bool secondSection = false)
    {
        using MemoryStream file = new();
        Uri item = new("/customXml/item1.xml", UriKind.Relative);
        Uri properties = new("/customXml/itemProps1.xml", UriKind.Relative);
        Uri unrelated = new("/customXml/item2.xml", UriKind.Relative);
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        using (Package package = Package.Open(file, FileMode.Create, FileAccess.ReadWrite))
        {
            PackagePart query = package.CreatePart(item, "application/xml");
            package.CreateRelationship(item, TargetMode.Internal, relationships + "customXml");
            package.CreatePart(properties, "application/vnd.openxmlformats-officedocument.customXmlProperties+xml");
            query.CreateRelationship(properties, TargetMode.Internal, relationships + "customXmlProps");
            using Stream xml = query.GetStream();
            XNamespace ns = "http://schemas.microsoft.com/DataMashup";
            new XElement(ns + "DataMashup", Mashup(formula, secondSection)).Save(xml);
            using Stream other = package.CreatePart(unrelated, "application/xml").GetStream();
            new XElement("DataMashup", "unrelated").Save(other);
        }

        using (Package package = Package.Open(file, FileMode.Open, FileAccess.ReadWrite))
        {
            IReadOnlyList<string> categories = MetadataCleaner.Clean(package);
            Assert.AreEqual(empty, categories.Contains("empty Power Query"));
        }

        using Package result = Package.Open(file, FileMode.Open, FileAccess.Read);
        Assert.AreEqual(!empty, result.PartExists(item));
        Assert.AreEqual(!empty, result.PartExists(properties));
        Assert.AreEqual(!empty, result.GetRelationships().Any());
        Assert.IsTrue(result.PartExists(unrelated));
    }

    internal static string Mashup(string formula, bool secondSection)
    {
        using MemoryStream zip = new();
        using (ZipArchive archive = new(zip, ZipArchiveMode.Create, leaveOpen: true))
        {
            using (StreamWriter writer = new(archive.CreateEntry("Formulas/Section1.m").Open()))
            {
                writer.Write(formula);
            }

            if (secondSection)
            {
                using StreamWriter writer = new(archive.CreateEntry("Formulas/Section2.m").Open());
                writer.Write("section Section2; shared Sales = 42;");
            }
        }

        byte[] payload = new byte[zip.Length + 8];
        BinaryPrimitives.WriteInt32LittleEndian(payload.AsSpan(4), (int)zip.Length);
        zip.ToArray().CopyTo(payload, 8);
        return Convert.ToBase64String(payload);
    }
}
