using OoxmlDocument = DocumentFormat.OpenXml.Wordprocessing.Document;

/// <summary>
/// Loads WordprocessingML into the SDK's tree as the SDK loads a package's main part, through the main part
/// of a package of its own, in memory. The SDK reads a package's part as Transitional when the package is,
/// as every package Morph reads is (StrictToTransitional comes first), but it reads XML given it any other
/// way (an element's InnerXml or constructor, OpenXmlReader) as ISO Strict, translating it to Transitional:
/// a Transitional <c>w:ind</c>'s <c>w:left</c> then reads as <c>w:start</c>, and <c>w:tblLook</c>'s
/// <c>w:firstRow</c> is folded into its <c>w:val</c>. So a body read a stretch at a time
/// (<see cref="BodyReader"/>) has each stretch loaded here, and reads as the whole part would have, but
/// for its smart tags: what they hold is loaded in their place (<see cref="SmartTags"/>).
/// </summary>
sealed class PartLoader : IDisposable
{
    static readonly XmlWriterSettings writerSettings = new()
    {
        Encoding = new UTF8Encoding(false),
        CloseOutput = false,
        // Text keeps its line feeds as they are, and a carriage return or an attribute's line break is
        // written as a character reference, so each reads back as it was.
        NewLineHandling = NewLineHandling.Entitize
    };

    readonly MemoryStream packageStream = new();
    readonly WordprocessingDocument package;
    readonly MainDocumentPart part;
    readonly MemoryStream xml = new();
    readonly MemoryStream stripped = new();

    public PartLoader()
    {
        package = WordprocessingDocument.Create(packageStream, WordprocessingDocumentType.Document, false);
        part = package.AddMainDocumentPart();
    }

    /// <summary>The bytes of XML the current load has written so far.</summary>
    public long Written => xml.Length;

    /// <summary>Whether the XML last loaded holds a name anywhere: what says a part has nothing of a kind.</summary>
    public bool Holds(ReadOnlySpan<byte> name) =>
        xml.GetBuffer().AsSpan(0, (int) xml.Length).IndexOf(name) >= 0;

    /// <summary>
    /// Loads a document whose element is <paramref name="root"/>, holding what <paramref name="write"/> writes.
    /// The document's tree is the loader's until the next load.
    /// </summary>
    public OoxmlDocument Load(ElementStart root, Action<XmlWriter> write)
    {
        xml.SetLength(0);
        using (var writer = XmlWriter.Create(xml, writerSettings))
        {
            root.Write(writer);
            write(writer);
            writer.WriteEndElement();
        }

        XmlNesting.Check(xml.GetBuffer().AsSpan(0, (int) xml.Length), "The document's body");

        var source = SmartTags.Strip(xml, stripped, writerSettings) ? stripped : xml;
        source.Position = 0;
        part.UnloadRootElement();
        part.FeedData(source);
        return part.Document ?? throw new InvalidOperationException("The loaded part has no document.");
    }

    public void Dispose()
    {
        package.Dispose();
        packageStream.Dispose();
        xml.Dispose();
        stripped.Dispose();
    }
}

/// <summary>An element's start tag, as it was read or made without attributes, to be written.</summary>
sealed class ElementStart
{
    readonly string prefix;
    readonly string localName;
    readonly string namespaceUri;
    readonly List<(string Prefix, string LocalName, string Namespace, string Value)> attributes = [];

    public ElementStart(string prefix, string localName, string namespaceUri)
    {
        this.prefix = prefix;
        this.localName = localName;
        this.namespaceUri = namespaceUri;
    }

    // reader: on the element. It is left there.
    public ElementStart(XmlReader reader)
    {
        prefix = reader.Prefix;
        localName = reader.LocalName;
        namespaceUri = reader.NamespaceURI;
        if (reader.MoveToFirstAttribute())
        {
            do
            {
                attributes.Add((reader.Prefix, reader.LocalName, reader.NamespaceURI, reader.Value));
            } while (reader.MoveToNextAttribute());

            reader.MoveToElement();
        }
    }

    public void Write(XmlWriter writer)
    {
        writer.WriteStartElement(prefix, localName, namespaceUri);
        foreach (var (attributePrefix, attributeName, attributeNamespace, value) in attributes)
        {
            writer.WriteAttributeString(attributePrefix, attributeName, attributeNamespace, value);
        }
    }
}
