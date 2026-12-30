/// <summary>
/// Takes smart tags (<c>w:smartTag</c>) out from around the text they mark. Word 2002 to 2007 wrapped each
/// date, place, name or stock symbol it recognised in one, in the middle of a sentence, and the text in it
/// prints as any other. The parser knows no smart tags, and reads nothing of what is in one: a sentence would
/// print without its date. What a tag holds is therefore made to stand in its place: out of the XML of a part
/// a <see cref="PartLoader"/> loads (<see cref="Strip"/>), and out of a tree the SDK has loaded itself
/// (<see cref="Unwrap"/>).
/// </summary>
static class SmartTags
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static readonly XmlReaderSettings readerSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        CloseInput = false
    };

    /// <summary>
    /// Copies <paramref name="xml"/> to <paramref name="stripped"/> without its smart tags. False, and
    /// nothing is copied, when it has none.
    /// </summary>
    public static bool Strip(MemoryStream xml, MemoryStream stripped, XmlWriterSettings settings)
    {
        if (xml.GetBuffer().AsSpan(0, (int) xml.Length).IndexOf("smartTag"u8) < 0)
        {
            return false;
        }

        xml.Position = 0;
        stripped.SetLength(0);
        using var reader = XmlReader.Create(xml, readerSettings);
        using var writer = XmlWriter.Create(stripped, settings);
        reader.Read();
        while (!reader.EOF)
        {
            switch (reader.NodeType)
            {
                case XmlNodeType.Element when IsMain(reader, "smartTagPr"):
                    reader.Skip();
                    break;
                case XmlNodeType.Element or XmlNodeType.EndElement when IsMain(reader, "smartTag"):
                    reader.Read();
                    break;
                case XmlNodeType.Element:
                    writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
                    writer.WriteAttributes(reader, true);
                    if (reader.IsEmptyElement)
                    {
                        writer.WriteEndElement();
                    }

                    reader.Read();
                    break;
                case XmlNodeType.EndElement:
                    writer.WriteFullEndElement();
                    reader.Read();
                    break;
                default:
                    writer.WriteNode(reader, true);
                    break;
            }
        }

        return true;
    }

    static bool IsMain(XmlReader reader, string localName) =>
        reader.LocalName == localName &&
        reader.NamespaceURI == main;

    /// <summary>
    /// Puts what each smart tag under <paramref name="root"/> holds in the tag's place. When
    /// <paramref name="restore"/> is given, how to put each tag back is added to it.
    /// </summary>
    public static void Unwrap(OpenXmlElement root, List<Action>? restore)
    {
        // In document order, so one in another stands in the other's place by the time it is taken out itself.
        foreach (var tag in root.Descendants<SmartTagRun>().ToList())
        {
            Replace(tag, restore);
        }
    }

    static void Replace(SmartTagRun tag, List<Action>? restore)
    {
        var parent = tag.Parent!;
        var before = tag.PreviousSibling();
        var children = tag.ChildElements.Where(_ => _ is not SmartTagProperties).ToList();
        foreach (var child in children)
        {
            child.Remove();
            parent.InsertBefore(child, tag);
        }

        tag.Remove();
        restore?.Add(() =>
        {
            foreach (var child in children)
            {
                child.Remove();
                tag.AppendChild(child);
            }

            if (before == null)
            {
                parent.PrependChild(tag);
                return;
            }

            parent.InsertAfter(tag, before);
        });
    }
}
