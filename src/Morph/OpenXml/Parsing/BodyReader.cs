/// <summary>
/// Reads a main document part's body a stretch at a time onto the end of <see cref="Body"/>, a body of the
/// reader's own, so that the SDK's tree of the whole body is never held: the parse takes each block from it
/// and lets go of those it has read (<c>DocumentParser.ParseElements</c>). Each stretch is about
/// <see cref="StretchBytes"/> of XML, copied node by node from the part and loaded by a
/// <see cref="PartLoader"/>, so its blocks are the elements the SDK would have loaded the whole part into.
/// </summary>
sealed class BodyReader : IDisposable
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    // Small, so that the tree of each stretch is collected young. large.docx parsed in 31 to 33 seconds
    // at 32 KB to 256 KB stretches, its peak working set 2.8 GB, little more than the parsed document's
    // own 2.6; at 1 MB it took 37 seconds and peaked at 3.1 GB, and at 4 MB 42 seconds and 3.7 GB, each
    // stretch's tree living long enough to be promoted and collected with the parsed document. At 8 KB
    // the loads began to cost: 35 seconds.
    public const int StretchBytes = 64 << 10;

    static readonly XmlReaderSettings readerSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        CloseInput = false
    };

    readonly PartLoader loader;
    readonly Action<OpenXmlElement>? fill;
    readonly int stretchBytes;
    readonly Stream stream;
    readonly XmlReader reader;
    readonly ElementStart document;
    readonly ElementStart? body;
    bool ended;

    /// <summary>The blocks read so far, less those the parse has taken out.</summary>
    public Body Body { get; } = new();

    /// <summary>Whether the part has a body.</summary>
    public bool HasBody => body != null;

    /// <param name="fill">
    /// Fills the bound content controls of a stretch that has any, before its blocks are handed on.
    /// </param>
    public BodyReader(MainDocumentPart part, PartLoader loader, int stretchBytes = StretchBytes, Action<OpenXmlElement>? fill = null)
    {
        this.loader = loader;
        this.fill = fill;
        this.stretchBytes = stretchBytes;
        stream = part.GetStream(FileMode.Open, FileAccess.Read);
        reader = XmlReader.Create(stream, readerSettings);
        if (reader.MoveToContent() != XmlNodeType.Element)
        {
            throw new InvalidOperationException("Document has no body");
        }

        document = new(reader);
        if (reader.IsEmptyElement)
        {
            ended = true;
            return;
        }

        reader.Read();
        while (!(reader.NodeType == XmlNodeType.Element && reader is { LocalName: "body", NamespaceURI: main }))
        {
            if (reader.NodeType == XmlNodeType.EndElement ||
                reader.EOF)
            {
                ended = true;
                return;
            }

            reader.Skip();
        }

        body = new(reader);
        if (reader.IsEmptyElement)
        {
            ended = true;
            return;
        }

        reader.Read();
    }

    /// <summary>
    /// Reads the body's next stretch onto the end of <see cref="Body"/>. False when the body was read to
    /// its end before, and nothing was added.
    /// </summary>
    public bool ReadMore()
    {
        if (ended)
        {
            return false;
        }

        var loaded = loader.Load(document, writer =>
        {
            body!.Write(writer);
            while (reader.NodeType != XmlNodeType.EndElement &&
                   !reader.EOF)
            {
                // Whitespace between blocks goes with the block after it, rather than making a stretch
                // with nothing in it.
                var block = reader.NodeType == XmlNodeType.Element;
                writer.WriteNode(reader, true);
                writer.Flush();
                if (block &&
                    loader.Written >= stretchBytes)
                {
                    break;
                }
            }

            if (reader.NodeType == XmlNodeType.EndElement ||
                reader.EOF)
            {
                ended = true;
            }

            writer.WriteEndElement();
        });

        var added = false;
        if (loaded.Body is { } stretch)
        {
            if (fill != null &&
                loader.Holds("dataBinding"u8))
            {
                fill(stretch);
            }

            while (stretch.FirstChild is { } child)
            {
                child.Remove();
                Body.AppendChild(child);
                added = true;
            }
        }

        return added || !ended;
    }

    public void Dispose()
    {
        reader.Dispose();
        stream.Dispose();
    }
}
