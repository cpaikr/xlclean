namespace XlClean.Core.Tests;

using System.IO.Compression;
using System.IO.Packaging;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using XlClean.Core.Profiles;
using static XlClean.Core.Tests.ExtractTestWorkbook;

[TestClass]
public sealed class MetadataCleaningTests
{
    [TestMethod]
    [DataRow(".xlsx")]
    [DataRow(".xlsm")]
    [DataRow(".xlsb")]
    public async Task ProfileCleansPrivateMetadataUnlessExplicitlyKept(string extension)
    {
        DirectoryInfo directory = Directory.CreateTempSubdirectory();
        try
        {
            string input = CreateFixture(directory.FullName, extension);
            ProfileRunRequest clean = new([input], Path.Combine(directory.FullName, "clean"), "client");
            ProfileRunRequest keep = new([input], Path.Combine(directory.FullName, "keep"), "client") { KeepMetadata = true };
            var cleaned = (await ProfileEngine.RunAsync(clean)).Single();
            var kept = (await ProfileEngine.RunAsync(keep)).Single();

            Assert.IsNotNull(cleaned.Report, cleaned.ErrorMessage);
            Assert.IsNotNull(kept.Report, kept.ErrorMessage);
            Assert.IsEmpty(kept.Report.RemovedMetadata);
            List<string> expected = ["creator", "lastModifiedBy", "Company", "Manager", "custom properties", "webextensions", "empty Power Query"];
            if (extension != ".xlsb")
            {
                expected.Add("absPath");
                expected.Add("wrn.*");
            }

            CollectionAssert.AreEquivalent(expected, cleaned.Report.RemovedMetadata.ToArray());
            AssertMetadata(cleaned.OutputPath!, false);
            AssertMetadata(kept.OutputPath!, true);
            AssertMetadata(input, true);
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    private static void AssertMetadata(string path, bool expected)
    {
        string text = AllText(path);
        foreach (string marker in new[] { "PrivateAuthor", "PrivateEditor", "PrivateCompany", "PrivateManager", "PrivateId",
                     "PrivateAddIn", "custom-properties", "webextensiontaskpanes" })
        {
            Assert.AreEqual(expected, text.Contains(marker, StringComparison.Ordinal), marker);
        }

        StringAssert.Contains(text, "Microsoft Excel");
        if (!path.EndsWith(".xlsb", StringComparison.OrdinalIgnoreCase))
        {
            Assert.AreEqual(expected, text.Contains("absPath", StringComparison.Ordinal));
            Assert.AreEqual(expected, text.Contains("PrivatePath", StringComparison.Ordinal));
            Assert.AreEqual(expected, text.Contains("wrn.Secret", StringComparison.Ordinal));
        }

        using ZipArchive zip = ZipFile.OpenRead(path);
        Assert.AreEqual(expected, zip.GetEntry("customXml/item1.xml") != null);
        Assert.AreEqual(expected, zip.GetEntry("docProps/custom.xml") != null);
        Assert.AreEqual(expected, zip.Entries.Any(entry => entry.FullName.StartsWith("xl/webextensions/", StringComparison.Ordinal)));
        using StreamReader reader = new(zip.GetEntry("[Content_Types].xml")!.Open());
        string types = reader.ReadToEnd();
        Assert.AreEqual(expected, types.Contains("webextension", StringComparison.Ordinal));
        Assert.AreEqual(expected, types.Contains("custom-properties", StringComparison.Ordinal));
    }

    private static string CreateFixture(string directory, string extension)
    {
        string input = XlsbTestFiles.Copy(extension == ".xlsb" ? "Profiles.xlsb" : "Profiles.xlsx", directory, "Share" + extension);
        if (extension == ".xlsm")
        {
            using ZipArchive archive = ZipFile.Open(input, ZipArchiveMode.Update);
            ZipArchiveEntry types = archive.GetEntry("[Content_Types].xml")!;
            string xml;
            using (StreamReader reader = new(types.Open()))
            {
                xml = reader.ReadToEnd();
            }

            types.Delete();
            using StreamWriter writer = new(archive.CreateEntry("[Content_Types].xml").Open());
            writer.Write(xml.Replace(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                StringComparison.Ordinal));
        }

        if (extension != ".xlsb")
        {
            const string block = """
                <mc:AlternateContent xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac">
                  <mc:Choice Requires="x15ac"><x15ac:absPath url="C:\PrivatePath\"/></mc:Choice>
                </mc:AlternateContent>
                """;
            ReplacePart(input, "/xl/workbook.xml", ReadPart(input, "/xl/workbook.xml")
                .Replace("<xr:revisionPtr", block + "<xr:revisionPtr", StringComparison.Ordinal)
                .Replace("</sheets>", """</sheets><definedNames><definedName name="wrn.Secret">42</definedName></definedNames>""", StringComparison.Ordinal));
        }

        ReplacePart(input, "/docProps/app.xml", ReadPart(input, "/docProps/app.xml")
            .Replace("<Company></Company>", "<Manager>PrivateManager</Manager><Company>PrivateCompany</Company>", StringComparison.Ordinal));
        using Package package = Package.Open(input, FileMode.Open, FileAccess.ReadWrite);
        package.PackageProperties.Creator = "PrivateAuthor";
        package.PackageProperties.LastModifiedBy = "PrivateEditor";
        string mashup = MetadataCleanerTests.Mashup("section Section1;", false);
        PackagePart query = Add("/customXml/item1.xml", "application/xml",
            $"""<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">{mashup}</DataMashup>""");
        Uri workbook = new(extension == ".xlsb" ? XlsbTestFiles.WorkbookUri : WorkbookUri, UriKind.Relative);
        package.GetPart(workbook).CreateRelationship(query.Uri, TargetMode.Internal, RelationshipNamespace + "/customXml");
        PackagePart custom = Add("/docProps/custom.xml", "application/vnd.openxmlformats-officedocument.custom-properties+xml", """
            <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
                        xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
              <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Id"><vt:lpwstr>PrivateId</vt:lpwstr></property>
            </Properties>
            """);
        package.CreateRelationship(custom.Uri, TargetMode.Internal, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties");
        PackagePart panes = Add("/xl/webextensions/taskpanes.xml", "application/vnd.ms-office.webextensiontaskpanes+xml", """
            <taskpanes xmlns="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <taskpane dockstate="right" visibility="0" width="350" row="0"><webextensionref r:id="rId1"/></taskpane>
            </taskpanes>
            """);
        const string relationships = "http://schemas.microsoft.com/office/2011/relationships/";
        package.CreateRelationship(panes.Uri, TargetMode.Internal, relationships + "webextensiontaskpanes");
        PackagePart extensionPart = Add("/xl/webextensions/webextension1.xml", "application/vnd.ms-office.webextension+xml", """
            <webextension xmlns="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{25CC02C2-7901-4F13-B177-060996785CDA}">
              <reference id="PrivateAddIn" version="1.0" store="en-US" storeType="OMEX"/>
              <alternateReferences/><properties/><bindings/><snapshot/>
            </webextension>
            """);
        panes.CreateRelationship(extensionPart.Uri, TargetMode.Internal, relationships + "webextension", "rId1");
        return input;

        PackagePart Add(string uri, string type, string xml)
        {
            PackagePart part = package.CreatePart(new Uri(uri, UriKind.Relative), type);
            using Stream stream = part.GetStream(FileMode.Create, FileAccess.Write);
            stream.Write(Encoding.UTF8.GetBytes(xml));
            return part;
        }
    }
}
