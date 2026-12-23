/// <summary>
/// The markup <see cref="WrappedContentTests"/> puts text in, and the reading of what the parser makes of it.
/// </summary>
static class WrappedContent
{
    const string namespaces =
        """
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:v="urn:schemas-microsoft-com:vml"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
        xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
        xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
        xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex"
        mc:Ignorable="w14 w15 w16se"
        """;

    const string author = "w:id=\"9\" w:author=\"Ann\" w:date=\"2026-01-01T00:00:00Z\"";

    static readonly byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    public static string R(string text) =>
        $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    public static string Deleted(string text) =>
        $"<w:r><w:delText>{text}</w:delText></w:r>";

    public static string P(string content) =>
        $"<w:p>{content}</w:p>";

    /// <summary>A paragraph with <paramref name="content"/> between marks, so what is lost shows.</summary>
    public static string Line(string content) =>
        P(R("&lt;") + content + R("&gt;"));

    public static string Smart(string content) =>
        $"<w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"place\">{content}</w:smartTag>";

    public static string CustomXml(string content) =>
        $"<w:customXml w:uri=\"urn:x\" w:element=\"thing\">{content}</w:customXml>";

    public static string Control(string content, string properties = "") =>
        $"<w:sdt><w:sdtPr><w:id w:val=\"1\"/>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";

    public static string Alternate(string choice, string fallback, string requires = "wps") =>
        $"<mc:AlternateContent><mc:Choice Requires=\"{requires}\">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>";

    public static string Tracked(string element, string content) =>
        $"<w:{element} {author}>{content}</w:{element}>";

    public static string Link(string content) =>
        $"<w:hyperlink r:id=\"link\">{content}</w:hyperlink>";

    public static string Math(string text) =>
        $"<m:oMath><m:r><m:t>{text}</m:t></m:r></m:oMath>";

    public static string SimpleField(string instruction, string content) =>
        $"<w:fldSimple w:instr=\" {instruction} \">{content}</w:fldSimple>";

    public static string Field(string instruction, string result) =>
        $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> {instruction} </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{result}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    /// <summary>The characters of a field, to stand in a run: its beginning, its code and what comes after.</summary>
    public static string FieldStart(string instruction) =>
        $"<w:fldChar w:fldCharType=\"begin\"/><w:instrText> {instruction} </w:instrText>";

    public const string FieldSeparator = "<w:fldChar w:fldCharType=\"separate\"/>";

    public const string FieldEnd = "<w:fldChar w:fldCharType=\"end\"/>";

    /// <summary>An embedded file, which <see cref="Document"/> gives each part that holds one.</summary>
    public const string Chunk = "<w:altChunk r:id=\"chunk\"/>";

    public static string Cell(string content) =>
        $"<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";

    public static string Row(params string[] cells) =>
        $"<w:tr>{string.Concat(cells.Select(_ => Cell(P(R(_)))))}</w:tr>";

    public static string Table(string rows) =>
        $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid>{rows}</w:tbl>";

    /// <summary>A picture in the line, to stand in a run.</summary>
    public const string Picture =
        """
        <w:drawing><wp:inline><wp:extent cx="127000" cy="127000"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="image"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>
        """;

    /// <summary>A floating text box, to stand in a run.</summary>
    public static string TextBox(string content) =>
        $"""
         <w:drawing><wp:anchor simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="4000000" cy="1500000"/><wp:wrapTopAndBottom/><wp:docPr id="7" name="box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="1500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFCC"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>
         """;

    /// <summary>The same in VML, as Word 2007 and before wrote one.</summary>
    public static string VmlTextBox(string content) =>
        $"""
         <w:pict><v:shape id="box" type="#_x0000_t202" style="position:absolute;margin-left:0;margin-top:0;width:300pt;height:120pt;z-index:1"><v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:shape></w:pict>
         """;

    /// <summary>
    /// A document of <paramref name="body"/>, whose links go to example.com, with a header, a footnote and a
    /// comment that hold what is given. The links of a header and a note go to addresses of their own, and
    /// <paramref name="chunk"/>, embedded in each part, reads <c>body</c>, <c>header</c> or <c>note</c> where
    /// it says <c>STORY</c>.
    /// </summary>
    public static byte[] Document(
        string body,
        string? header = null,
        string? footnote = null,
        string? comment = null,
        string? chunk = null,
        string chunkType = "text/html",
        string styles = "")
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.AddHyperlinkRelationship(new("https://example.com/"), true, "link");
            using (var data = new MemoryStream(png))
            {
                main.AddImagePart(ImagePartType.Png, "image").FeedData(data);
            }

            Embed(main, chunk, chunkType, "body");
            Write(main.AddNewPart<StyleDefinitionsPart>(), "styles", styles);
            var section = "";
            if (header != null)
            {
                var part = main.AddNewPart<HeaderPart>("header");
                part.AddHyperlinkRelationship(new("https://example.com/header"), true, "link");
                Embed(part, chunk, chunkType, "header");
                Write(part, "hdr", header);
                section = "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"header\"/></w:sectPr>";
            }

            if (footnote != null)
            {
                var part = main.AddNewPart<FootnotesPart>();
                part.AddHyperlinkRelationship(new("https://example.com/note"), true, "link");
                Embed(part, chunk, chunkType, "note");
                Write(part, "footnotes", $"<w:footnote w:id=\"1\">{footnote}</w:footnote>");
            }

            if (comment != null)
            {
                Write(main.AddNewPart<WordprocessingCommentsPart>(), "comments", $"<w:comment {author}>{comment}</w:comment>");
            }

            Write(main, "document", $"<w:body>{body}{section}</w:body>");
        }

        return stream.ToArray();
    }

    static void Embed(OpenXmlPart part, string? chunk, string chunkType, string story)
    {
        if (chunk == null)
        {
            return;
        }

        using var data = new MemoryStream(Encoding.UTF8.GetBytes(chunk.Replace("STORY", story)));
        part.AddNewPart<AlternativeFormatImportPart>(chunkType, "chunk").FeedData(data);
    }

    // The markup as it is, rather than as the SDK would write a tree of it.
    static void Write(OpenXmlPart part, string root, string content)
    {
        using var data = new MemoryStream(Encoding.UTF8.GetBytes($"<w:{root} {namespaces}>{content}</w:{root}>"));
        part.FeedData(data);
    }

    public static ParsedDocument Parse(byte[] docx)
    {
        using var stream = new MemoryStream(docx);
        return new DocumentParser().Parse(stream);
    }

    public static Task Reads(string body, string expected) =>
        ReadsAlike(Document(body), _ => Describe(_.Elements), expected);

    /// <summary>
    /// Checks what a parse makes of a document, each way it is read: its body a stretch at a time, as a
    /// conversion does; its whole tree, with each run's place in it kept, as a viewer does; and a tree someone
    /// else holds, as an editor does, which the parse has to leave as it found it.
    /// </summary>
    public static async Task ReadsAlike(byte[] docx, Func<ParsedDocument, string> describe, string expected)
    {
        await Assert.That(describe(Parse(docx))).IsEqualTo(expected);

        using var captured = new MemoryStream(docx);
        await Assert.That(describe(new DocumentParser(captureSources: true).Parse(captured))).IsEqualTo(expected);

        using var stream = new MemoryStream(docx);
        using var package = WordprocessingDocument.Open(stream, false);
        var before = Trees(package);
        var borrowed = describe(new DocumentParser(captureSources: true).Parse(package));
        await Assert.That(borrowed).IsEqualTo(expected);
        await Assert.That(Trees(package)).IsEqualTo(before);
    }

    static string Trees(WordprocessingDocument package) =>
        string.Join(
            '\n',
            package.GetAllParts()
                .OrderBy(_ => _.Uri.OriginalString, StringComparer.Ordinal)
                .Select(_ => _.RootElement?.OuterXml));

    /// <summary>
    /// The elements in order: a paragraph's runs in brackets, a table's rows by semicolons, their cells by
    /// commas and a cell's paragraphs by pluses. A run is its text (or what it is, when it is not text),
    /// after + or - when a tracked change inserted or deleted it, and before what it links to.
    /// </summary>
    public static string Describe(IEnumerable<DocumentElement> elements) =>
        string.Join(
            ' ',
            elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => $"[{string.Join('|', paragraph.Runs.Select(Describe))}]",
                TableElement table => $"table({string.Join(';', table.Rows.Select(row => string.Join(',', row.Cells.Select(Describe))))})",
                FloatingTextBoxElement box => $"box({Describe(box.Content)})",
                PageBreakElement => "page",
                SectionBreakElement => "section",
                _ => _.GetType().Name
            }));

    static string Describe(TableCell cell) =>
        string.Join('+', cell.Content.OfType<ParagraphElement>().Select(_ => _.Runs.Text()));

    static string Describe(Run run)
    {
        var mark = run.Properties.Revision switch
        {
            TrackedRevision.Inserted => "+",
            TrackedRevision.Deleted => "-",
            _ => ""
        };
        var text = run.Text;
        if (run.InlineImageData != null)
        {
            text = "picture";
        }
        else if (run.PageField != PageFieldKind.None)
        {
            text = $"{{{run.PageField}}}";
        }

        var control = run.FormControl == null ? "" : $"({run.FormControl.Kind})";
        var link = run.HyperlinkUrl == null ? "" : $"@{run.HyperlinkUrl}";
        return $"{mark}{text}{control}{link}";
    }
}
