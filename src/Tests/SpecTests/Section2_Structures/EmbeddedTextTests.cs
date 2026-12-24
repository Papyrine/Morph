using static EmbeddedFile;

/// <summary>
/// A text file a document embeds (<c>w:altChunk</c>) is printed a line to a paragraph, in Courier New, whatever is
/// in it. The lines are what Word 16 printed of the same documents, read off its XPS (2026-12-24).
/// </summary>
public class EmbeddedTextTests
{
    static readonly string styles = Defaults(Font("Calibri") + Size(16), After(5)) + Normal(Color("C00000"));

    [Test]
    [Arguments(
        "a < b & c > d &amp; <b>bold</b>\r\n<p>second</p>\r\n",
        """
        1 72.1 105.7 Courier New 11 000000 a<b&c>d&amp;<b>bold</b>
        1 72.1 117.7 Courier New 11 000000 <p>second</p>
        1 72.1 136.3 Calibri 16 C00000 after
        """)]
    [Arguments(
        "one\r\n\r\n\r\nfour",
        """
        1 72.1 105.7 Courier New 11 000000 one
        1 72.1 141.1 Courier New 11 000000 four
        1 72.1 159.7 Calibri 16 C00000 after
        """)]
    [Arguments(
        "one\ntwo\n",
        """
        1 72.1 105.7 Courier New 11 000000 one
        1 72.1 117.7 Courier New 11 000000 two
        1 72.1 147.7 Calibri 16 C00000 after
        """)]
    [Arguments(
        "one\rtwo\r",
        """
        1 72.1 105.7 Courier New 11 000000 one
        1 72.1 117.7 Courier New 11 000000 two
        1 72.1 147.7 Calibri 16 C00000 after
        """)]
    [Arguments(
        "one\ftwo\r\nthree\r\n\f\r\nfour",
        """
        1 72.1 105.7 Courier New 11 000000 one
        2 72.1 81.0 Courier New 11 000000 two
        2 72.1 93.1 Courier New 11 000000 three
        3 72.1 81.0 Courier New 11 000000 four
        3 72.1 99.7 Calibri 16 C00000 after
        """)]
    [Arguments(
        "one\vtwo\r\n\ta tab first\u0007\r\n    four spaces",
        """
        1 72.1 105.7 Courier New 11 000000 one
        1 72.1 117.7 Courier New 11 000000 two
        1 108.1 129.1 Courier New 11 000000 atabfirst
        1 72.1 141.1 Courier New 11 000000 fourspaces
        1 72.1 159.7 Calibri 16 C00000 after
        """)]
    public async Task ALine_IsAParagraph(string text, string expected) =>
        await Prints(Embedding(text, styles), "1 72.1 87.7 Calibri 16 C00000 before\n" + expected);

    // The return and line feed that end a file end its last line; a line feed by itself starts one more
    [Test]
    [Arguments("", 1)]
    [Arguments("one", 1)]
    [Arguments("one\r\n", 1)]
    [Arguments("one\r\n\r\n", 2)]
    [Arguments("one\n", 2)]
    [Arguments("one\n\r\n", 2)]
    [Arguments("one\r\n\n", 3)]
    [Arguments("one\r\r\n", 1)]
    [Arguments("\r\n", 2)]
    [Arguments("\r\n\r\n", 2)]
    [Arguments("\n", 2)]
    [Arguments("\r", 1)]
    public async Task AFilesEnd_IsItsLastLines(string text, int paragraphs)
    {
        using var stream = new MemoryStream(Embedding(text, styles));
        await Assert.That(new DocumentParser().Parse(stream).Elements.Count).IsEqualTo(paragraphs + 2);
    }

    // It is set in a style of its own, on which neither the look nor the place of the text around it tells
    [Test]
    public async Task ItsLook_IsNotTheDocuments()
    {
        await Prints(
            Embedding("one\r\ntwo\r\n", Defaults(Font("Calibri") + Size(16), After(5)) + Normal("<w:b/><w:i/>" + Color("C00000"))),
            """
            1 72.1 87.7 Calibri bold italic 16 C00000 before
            1 72.1 105.7 Courier New 11 000000 one
            1 72.1 117.7 Courier New 11 000000 two
            1 72.1 136.3 Calibri bold italic 16 C00000 after
            """);
        await Prints(
            Embedding(
                "one\r\ntwo\r\n",
                Defaults(Font("Calibri") + Size(16), After(5)) +
                Normal(paragraph: "<w:spacing w:before=\"480\" w:after=\"240\" w:line=\"480\" w:lineRule=\"auto\"/><w:ind w:left=\"1440\" w:right=\"720\"/><w:jc w:val=\"right\"/>")),
            """
            1 461.9 111.1 Calibri 16 000000 before
            1 72.1 156.1 Courier New 11 000000 one
            1 72.1 168.1 Courier New 11 000000 two
            1 473.2 210.2 Calibri 16 000000 after
            """);
    }

    // Unless the document has a style of that name, which gives it all but its face and size. A file that keeps its
    // own look has none of it.
    [Test]
    public async Task ADocumentsPlainText_IsItsStyle()
    {
        var own = Style("Txt", "Plain Text", After(10, 360), Font("Georgia") + Size(20) + "<w:b/>" + Color("0000FF"));
        await Prints(
            Embedding("one\r\ntwo\r\n", styles + own),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 105.7 Courier New bold 11 0000FF one
            1 72.1 133.3 Courier New bold 11 0000FF two
            1 72.1 168.1 Calibri 16 C00000 after
            """);

        // The room after the last of its paragraphs is still the style's
        await Prints(
            Document(P("before") + Matched + P("after"), styles + own, file: "one\r\ntwo\r\n"u8.ToArray(), fileType: "text/plain"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 105.7 Courier New 11 000000 one
            1 72.1 117.7 Courier New 11 000000 two
            1 72.1 151.9 Calibri 16 C00000 after
            """);
    }

    [Test]
    [Arguments("text/plain", "utf-8", "é€x Привет")]
    [Arguments("text/plain", "utf-16", "é€x Привет")]
    [Arguments("text/plain", "utf-16BE", "é€x Привет")]
    [Arguments("text/plain", "windows-1252", "é€x “q” – Ÿ")]
    [Arguments("text/plain; charset=windows-1251", "windows-1251", "Привет мир")]
    public async Task ItsLetters_AreRead(string contentType, string encoding, string text)
    {
        var written = CodePagesEncodingProvider.Instance.GetEncoding(encoding) ?? Encoding.GetEncoding(encoding);
        var file = written.GetPreamble().Concat(written.GetBytes(text)).ToArray();
        await Prints(
            Document(P("before") + Chunk + P("after"), styles, file: file, fileType: contentType),
            $"""
             1 72.1 87.7 Calibri 16 C00000 before
             1 72.1 105.7 Courier New 11 000000 {text.Replace(" ", "")}
             1 72.1 124.3 Calibri 16 C00000 after
             """);
    }

    [Test]
    public async Task AFile_IsReadInACellAndAHeader()
    {
        const string openTable = "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>";
        await Prints(
            Document(P("before") + openTable + Chunk + "</w:tc></w:tr></w:tbl>" + P("after"), styles, file: "one\r\ntwo\r\n"u8.ToArray(), fileType: "text/plain"),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.7 105.7 Courier New 11 000000 one
            1 72.7 117.7 Courier New 11 000000 two
            1 72.1 136.3 Calibri 16 C00000 after
            """);
        var header = Document(
            P("body"),
            section: Letter.Replace("<w:sectPr>", "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"h1\"/>"),
            headers: [Chunk + P("after")],
            file: "one\r\n<two>"u8.ToArray(),
            fileType: "text/plain");
        await WrappedContent.ReadsAlike(header, _ => WrappedContent.Describe(_.Header!.Elements), "[one] [<two>] [after]");
    }

    // A package has no text in it, and no document has as many lines as the other
    [Test]
    public async Task AFileOutOfBounds_IsLeftOut()
    {
        foreach (var file in new[] {Document(P("inner")), Encoding.UTF8.GetBytes(new string('\n', 600_000))})
        {
            await Prints(
                Document(P("before") + Chunk + P("after"), styles, file: file, fileType: "text/plain"),
                """
                1 72.1 87.7 Calibri 16 C00000 before
                1 72.1 112.3 Calibri 16 C00000 after
                """);
        }
    }

    static byte[] Embedding(string text, string look) =>
        Document(P("before") + Chunk + P("after"), look, file: Encoding.UTF8.GetBytes(text), fileType: "text/plain");
}
