using static WrappedContent;

/// <summary>The documents of <see cref="DataBindingTests"/>: controls bound to the XML the document holds.</summary>
static class BoundContent
{
    public const string StoreId = "{11111111-2222-3333-4444-555555555555}";
    public const string CoreId = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";
    public const string ExtendedId = "{6668398D-A668-4E3E-A5EB-62B293D839F1}";
    public const string CoverPageId = "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}";

    public const string TextOnly = "<w:text/>";
    public const string Lines = "<w:text w:multiLine=\"1\"/>";
    public const string Showing = "<w:showingPlcHdr/>";

    /// <summary>What binds a control to a node of <see cref="Store"/>: <c>x</c> is its namespace's prefix.</summary>
    public static string Binding(string path, string prefix = "w", string? storeId = StoreId, string prefixes = "xmlns:x='urn:x'") =>
        $"<{prefix}:dataBinding w:prefixMappings=\"{prefixes}\" w:xpath=\"{path}\"{(storeId == null ? "" : $" w:storeItemID=\"{storeId}\"")}/>";

    /// <summary>A control that holds the run "held", in bold, or <paramref name="content"/>.</summary>
    public static string Bound(string path, string kind = TextOnly, string? content = null, string prefix = "w") =>
        Control(content ?? Held, Binding(path, prefix) + kind);

    public const string Held = "<w:r><w:rPr><w:b/></w:rPr><w:t>held</w:t></w:r>";

    /// <summary>A store's XML: <paramref name="nodes"/> under <c>/x:root</c>.</summary>
    public static string Store(string nodes) =>
        $"<root xmlns=\"urn:x\">{nodes}</root>";

    /// <summary>A placeholder of the glossary, whose category has a name of its own as Word's have.</summary>
    public static string Placeholder(string name, string content) =>
        $"<w:docPart><w:docPartPr><w:name w:val=\"{name}\"/><w:category><w:name w:val=\"General\"/><w:gallery w:val=\"placeholder\"/></w:category><w:types><w:type w:val=\"bbPlcHdr\"/></w:types></w:docPartPr><w:docPartBody>{content}</w:docPartBody></w:docPart>";

    public static string Names(string placeholder) =>
        $"<w:placeholder><w:docPart w:val=\"{placeholder}\"/></w:placeholder>";

    /// <summary>A document with data stores, each its XML and its id, and the parts Word keeps its own in.</summary>
    public static byte[] With(
        byte[] docx,
        IEnumerable<(string Xml, string? Id)> stores,
        string? core = null,
        string? extended = null,
        string? glossary = null)
    {
        var stream = new MemoryStream();
        stream.Write(docx);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            var main = package.MainDocumentPart!;
            foreach (var (xml, id) in stores)
            {
                var part = main.AddCustomXmlPart(CustomXmlPartType.CustomXml);
                Write(part, xml);
                if (id != null)
                {
                    Write(
                        part.AddNewPart<CustomXmlPropertiesPart>(),
                        $"<ds:datastoreItem ds:itemID=\"{id}\" xmlns:ds=\"http://schemas.openxmlformats.org/officeDocument/2006/customXml\"/>");
                }
            }

            if (core != null)
            {
                Write(
                    package.AddCoreFilePropertiesPart(),
                    $"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\">{core}</cp:coreProperties>");
            }

            if (extended != null)
            {
                Write(
                    package.AddExtendedFilePropertiesPart(),
                    $"<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">{extended}</Properties>");
            }

            if (glossary != null)
            {
                Write(
                    main.AddNewPart<GlossaryDocumentPart>(),
                    $"<w:glossaryDocument xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:docParts>{glossary}</w:docParts></w:glossaryDocument>");
            }
        }

        return stream.ToArray();
    }

    /// <summary>A document of a body bound to one store.</summary>
    public static byte[] Bind(string body, string nodes, string? glossary = null, string styles = "") =>
        With(Document(body, styles: styles), [(Store(nodes), StoreId)], glossary: glossary);

    static void Write(OpenXmlPart part, string xml)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        part.FeedData(data);
    }

    /// <summary>The XML of a document's custom XML parts, in the order they are listed.</summary>
    public static string StoresOf(byte[] docx)
    {
        using var stream = new MemoryStream(docx);
        using var package = WordprocessingDocument.Open(stream, false);
        return string.Join('\n', package.MainDocumentPart!.CustomXmlParts.Select(TextOf));
    }

    public static string TextOf(OpenXmlPart part)
    {
        using var reader = new StreamReader(part.GetStream(FileMode.Open, FileAccess.Read));
        return reader.ReadToEnd();
    }
}
