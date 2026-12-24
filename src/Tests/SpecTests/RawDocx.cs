/// <summary>
/// Builds a small document from the markup of its parts, written to the package as it stands. The SDK's
/// own constructors read markup as Strict and rename attributes such as <c>w:ind/@w:left</c>, which is
/// the difference the tests of the parser's readers are about.
/// </summary>
static class RawDocx
{
    const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string contentTypes = "application/vnd.openxmlformats-officedocument.wordprocessingml";

    const string namespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
        "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
        "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" " +
        "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" " +
        "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" " +
        "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" " +
        "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" " +
        "xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" " +
        "xmlns:v=\"urn:schemas-microsoft-com:vml\"";

    /// <param name="body">What stands in <c>w:body</c>.</param>
    /// <param name="styles">What stands in <c>w:styles</c>.</param>
    /// <param name="settings">What stands in <c>w:settings</c>.</param>
    /// <param name="numbering">What stands in <c>w:numbering</c>.</param>
    /// <param name="footnotes">What stands in <c>w:footnotes</c>.</param>
    /// <param name="endnotes">What stands in <c>w:endnotes</c>.</param>
    /// <param name="documentRelationships">
    /// Further <c>Relationship</c> elements of the main part, whose targets the package need not hold.
    /// </param>
    public static byte[] Build(string body, string? styles = null, string? settings = null, string? numbering = null, string? footnotes = null, string? endnotes = null, string documentRelationships = "")
    {
        var parts = new List<(string Name, string Root, string Content)>
        {
            ("document", "document", $"<w:body>{body}</w:body>")
        };

        void Add(string name, string? content)
        {
            if (content != null)
            {
                parts.Add((name, name, content));
            }
        }

        Add("styles", styles);
        Add("settings", settings);
        Add("numbering", numbering);
        Add("footnotes", footnotes);
        Add("endnotes", endnotes);

        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Entry(string name, string content)
            {
                using var stream = zip.CreateEntry(name).Open();
                using var writer = new StreamWriter(stream);
                writer.Write(content);
            }

            var overrides = string.Concat(parts.Select(_ =>
                $"""<Override PartName="/word/{_.Name}.xml" ContentType="{contentTypes}.{(_.Name == "document" ? "document.main" : _.Name)}+xml"/>"""));
            Entry(
                "[Content_Types].xml",
                $"""
                 <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                 <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                 <Default Extension="xml" ContentType="application/xml"/>
                 <Default Extension="png" ContentType="image/png"/>
                 {overrides}
                 </Types>
                 """);
            Entry("_rels/.rels", Relationships($"""<Relationship Id="rId1" Type="{relationships}/officeDocument" Target="word/document.xml"/>"""));

            var partRelationships = string.Concat(parts.Skip(1).Select(_ =>
                $"""<Relationship Id="{_.Name}" Type="{relationships}/{_.Name}" Target="{_.Name}.xml"/>"""));
            Entry("word/_rels/document.xml.rels", Relationships(partRelationships + documentRelationships));

            foreach (var part in parts)
            {
                Entry($"word/{part.Name}.xml", $"<w:{part.Root} {namespaces}>{part.Content}</w:{part.Root}>");
            }
        }

        return buffer.ToArray();
    }

    public static ParsedDocument Parse(byte[] docx)
    {
        using var stream = new MemoryStream(docx);
        return new DocumentParser().Parse(stream);
    }

    static string Relationships(string content) =>
        $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{content}</Relationships>""";
}
