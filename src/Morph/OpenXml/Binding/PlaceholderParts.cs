/// <summary>
/// The placeholders of a document's content controls: the building blocks of its glossary document that a
/// <c>w:placeholder</c> names, which a control bound to nothing but blank XML shows.
/// </summary>
/// <remarks>
/// Read from the part's XML and not through the SDK's <see cref="GlossaryDocumentPart.GlossaryDocument"/>,
/// whose tree a live package would hold and write out again. Nothing else reads the glossary, so
/// <see cref="WordPackage"/> has not looked at how deep it nests; <see cref="PartLoader"/> does.
/// </remarks>
sealed class PlaceholderParts(WordprocessingDocument document, BindingBudget budget)
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    Dictionary<string, List<OpenXmlElement>>? parts;

    /// <summary>The blocks a building block holds, to be copied, or null when there is none of that name.</summary>
    public IReadOnlyList<OpenXmlElement>? Named(string name)
    {
        parts ??= Read();
        return parts.GetValueOrDefault(name);
    }

    Dictionary<string, List<OpenXmlElement>> Read()
    {
        var read = new Dictionary<string, List<OpenXmlElement>>(StringComparer.Ordinal);
        if (document.MainDocumentPart?.GlossaryDocumentPart is not { } glossary)
        {
            return read;
        }

        try
        {
            using var stream = glossary.GetStream(FileMode.Open, FileAccess.Read);
            var bytes = EmbeddedBytes.Read(stream, budget.Xml);
            budget.TakeXml(bytes?.Length ?? budget.Xml);
            if (bytes == null)
            {
                return read;
            }

            var names = new List<string>();
            using var reader = XmlReader.Create(
                new MemoryStream(bytes),
                new()
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                });
            using var loader = new PartLoader();
            var loaded = loader.Load(new("w", "document", main), writer =>
            {
                writer.WriteStartElement("w", "body", main);
                Write(reader, writer, names);
                writer.WriteEndElement();
            });

            // Each building block's content stands in a control of its own, in the order of the names
            var held = loaded.Body?.Elements<SdtBlock>().ToList() ?? [];
            for (var index = 0; index < Math.Min(held.Count, names.Count); index++)
            {
                if (held[index].SdtContentBlock is { } content)
                {
                    var blocks = content.ChildElements.Where(_ => _.IsBlock()).ToList();
                    foreach (var block in blocks)
                    {
                        block.Remove();
                        ForeignMarkup.Remove(block);
                    }

                    read.TryAdd(names[index], blocks);
                }
            }
        }
        catch (Exception exception) when (exception is XmlException or IOException or InvalidDataException or InvalidOperationException)
        {
            // A damaged glossary costs its placeholders, as a missing one does
            read.Clear();
        }

        return read;
    }

    static void Write(XmlReader reader, XmlWriter writer, List<string> names)
    {
        var name = "";
        reader.MoveToContent();
        while (!reader.EOF)
        {
            if (reader.NodeType != XmlNodeType.Element ||
                reader.NamespaceURI != main)
            {
                reader.Read();
                continue;
            }

            switch (reader.LocalName)
            {
                // Its properties come first, its name in them
                case "docPart":
                    name = "";
                    reader.Read();
                    break;
                // Which has a name of its own
                case "category":
                    reader.Skip();
                    break;
                case "name":
                    name = reader.GetAttribute("val", main) ?? "";
                    reader.Read();
                    break;
                case "docPartBody":
                    names.Add(name);
                    writer.WriteStartElement("w", "sdt", main);
                    writer.WriteStartElement("w", "sdtContent", main);
                    WriteContent(reader, writer);
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                    break;
                default:
                    reader.Read();
                    break;
            }
        }
    }

    // What the element the reader is on holds. The reader is left after it.
    static void WriteContent(XmlReader reader, XmlWriter writer)
    {
        if (reader.IsEmptyElement)
        {
            reader.Read();
            return;
        }

        var depth = reader.Depth;
        reader.Read();
        while (!reader.EOF &&
               reader.Depth > depth)
        {
            writer.WriteNode(reader, true);
        }

        reader.Read();
    }
}
