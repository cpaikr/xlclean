namespace XlClean.Core;

using System.Globalization;
using System.IO.Packaging;
using System.Text;
using System.Xml;
using System.Xml.Linq;

/// <summary>
/// Reading and writing rules for operations that rewrite OpenXML parts through
/// System.IO.Packaging, so that what is not changed is written back as read.
/// </summary>
internal static class OpenXmlPartXml
{
    private const int BufferSize = 1024 * 1024;

    /// <summary>Reads every node, whitespace included, and refuses DTDs.</summary>
    public static XmlReaderSettings ReaderSettings { get; } = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
    };

    /// <summary>
    /// Reads content only: refuses DTDs and skips comments, processing instructions, and
    /// insignificant whitespace. For parts that are scanned or compared, not written back.
    /// </summary>
    public static XmlReaderSettings ScanSettings { get; } = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        IgnoreWhitespace = true,
    };

    /// <summary>
    /// Writes UTF-8 without a declaration; <see cref="WriteDeclaration"/> writes Excel's.
    /// </summary>
    /// <remarks>
    /// Entitize writes tab, line feed, and carriage return inside attributes, and carriage return
    /// inside text, as character references. Written raw, a reader would normalize them to spaces
    /// and line feeds, so multi-line validation prompts or header text would change.
    /// </remarks>
    public static XmlWriterSettings WriterSettings { get; } = new()
    {
        Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
        OmitXmlDeclaration = true,
        ConformanceLevel = ConformanceLevel.Auto,
        NewLineHandling = NewLineHandling.Entitize,
        CheckCharacters = false,
    };

    /// <summary>
    /// XmlWriter only writes its own declaration form, so Excel's is written as bytes ahead of
    /// it. The writer always emits UTF-8, so the declaration says so whatever the source declared.
    /// </summary>
    public static void WriteDeclaration(Stream output, string? version, string? standalone, string lineBreak)
    {
        StringBuilder text = new($"<?xml version=\"{version ?? "1.0"}\" encoding=\"UTF-8\"");
        if (standalone is not null)
        {
            text.Append(CultureInfo.InvariantCulture, $" standalone=\"{standalone}\"");
        }

        text.Append("?>").Append(lineBreak);
        output.Write(Encoding.UTF8.GetBytes(text.ToString()));
    }

    /// <summary>Loads a small part with its whitespace, for an in-memory edit.</summary>
    public static XDocument Load(PackagePart part)
    {
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader reader = XmlReader.Create(stream, ReaderSettings);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    /// <summary>
    /// Writes a part loaded by <see cref="Load"/> back, with Excel's declaration and every node
    /// outside the root, such as comments and processing instructions, where it was.
    /// </summary>
    public static void Save(PackagePart part, XDocument document)
    {
        _ = document.Root ?? throw new InvalidDataException($"Part '{part.Uri}' has no root element.");
        using Stream output = part.GetStream(FileMode.Create, FileAccess.Write);
        IEnumerable<XNode> nodes = document.Nodes();
        if (document.Declaration is { } declaration)
        {
            // Excel writes a line break after the declaration. A loaded document keeps that
            // whitespace only when a comment or processing instruction follows it, so it is
            // written here and skipped there.
            WriteDeclaration(output, declaration.Version, declaration.Standalone, lineBreak: "\r\n");
            nodes = nodes.SkipWhile(node => node is XText);
        }

        using XmlWriter writer = XmlWriter.Create(output, WriterSettings);
        foreach (XNode node in nodes)
        {
            node.WriteTo(writer);
        }
    }

    /// <summary>
    /// Streams a part through <paramref name="copy"/> into a staging file beside the workbook,
    /// then replaces the part with it. Excel's XML declaration is written back as read.
    /// </summary>
    /// <param name="part">The part to rewrite.</param>
    /// <param name="workbookPath">The staged workbook, whose directory holds the staging file.</param>
    /// <param name="copy">
    /// Called with the reader on the first node after the declaration; copies to the end of the
    /// document. Not called for a part with nothing after its declaration.
    /// </param>
    /// <param name="cancellationToken">Checked before the part is replaced.</param>
    /// <remarks>
    /// System.IO.Packaging opens a writable package in update mode, which holds each part it
    /// rewrites in memory, so a single part is limited to what a memory stream can hold (about
    /// 2 GB uncompressed). Larger parts fail the file safely as unexpected.
    /// </remarks>
    public static void Rewrite(
        PackagePart part,
        string workbookPath,
        Action<XmlReader, XmlWriter> copy,
        CancellationToken cancellationToken)
    {
        string stagingPath = Path.Combine(
            Path.GetDirectoryName(workbookPath)!,
            $".xlclean-{Guid.NewGuid():N}.part.tmp");
        try
        {
            using (Stream source = part.GetStream(FileMode.Open, FileAccess.Read))
            using (FileStream staging = new(stagingPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, BufferSize))
            using (XmlReader reader = XmlReader.Create(source, ReaderSettings))
            {
                bool hasNode = reader.Read();
                if (hasNode && reader.NodeType == XmlNodeType.XmlDeclaration)
                {
                    // The whitespace after the declaration is a node the copy writes back itself.
                    WriteDeclaration(
                        staging,
                        reader.GetAttribute("version"),
                        reader.GetAttribute("standalone"),
                        lineBreak: string.Empty);
                    hasNode = reader.Read();
                }

                using XmlWriter writer = XmlWriter.Create(staging, WriterSettings);
                if (hasNode)
                {
                    copy(reader, writer);
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            using FileStream transformed = new(stagingPath, FileMode.Open, FileAccess.Read, FileShare.Read, BufferSize);
            using Stream destination = part.GetStream(FileMode.Create, FileAccess.Write);
            transformed.CopyTo(destination, BufferSize);
        }
        finally
        {
            WorkbookBatchPipeline.TryDeleteStagingFile(stagingPath);
        }
    }

    /// <summary>
    /// Removes an element and the indentation before it, so pretty-printed parts stay tidy.
    /// </summary>
    public static void RemoveWithLeadingWhitespace(XElement element)
    {
        if (element.PreviousNode is XText text && string.IsNullOrWhiteSpace(text.Value))
        {
            text.Remove();
        }

        element.Remove();
    }

    /// <summary>
    /// Copies the reader's current node to the writer: an element's start tag with its
    /// attributes (and end tag when empty), an end tag, or a leaf node.
    /// </summary>
    public static void CopyNode(XmlReader reader, XmlWriter writer)
    {
        switch (reader.NodeType)
        {
            case XmlNodeType.Element:
                bool empty = reader.IsEmptyElement;
                writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                writer.WriteAttributes(reader, defattr: false);
                reader.MoveToElement();
                if (empty)
                {
                    writer.WriteEndElement();
                }

                break;

            case XmlNodeType.EndElement:
                writer.WriteFullEndElement();
                break;

            case XmlNodeType.Text:
                writer.WriteString(reader.Value);
                break;

            case XmlNodeType.CDATA:
                writer.WriteCData(reader.Value);
                break;

            case XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace:
                writer.WriteWhitespace(reader.Value);
                break;

            case XmlNodeType.Comment:
                writer.WriteComment(reader.Value);
                break;

            case XmlNodeType.ProcessingInstruction:
                writer.WriteProcessingInstruction(reader.Name, reader.Value);
                break;

            case XmlNodeType.EntityReference:
                writer.WriteEntityRef(reader.Name);
                break;
        }
    }
}
