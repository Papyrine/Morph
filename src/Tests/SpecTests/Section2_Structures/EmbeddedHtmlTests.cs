using static WrappedContent;

/// <summary>
/// An embedded HTML file (<c>w:altChunk</c>) is read wherever a paragraph can stand, not in the body alone: one
/// in a table cell, a header, a note or a text box was dropped without a trace. Each expectation here is what
/// Word 16 printed of the same markup (2026-12-24).
/// </summary>
public class EmbeddedHtmlTests
{
    const string html = "<p>A</p><p>B</p>";

    // Text above a chunk with no space after it, and a break of the page above one.
    const string above = "<w:p><w:pPr><w:spacing w:after=\"0\"/></w:pPr><w:r><w:t>above</w:t></w:r></w:p>";

    const string pageBreak = "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>";

    [Test]
    [Arguments(Chunk)]
    [Arguments($"<w:sdt><w:sdtContent>{Chunk}</w:sdtContent></w:sdt>")]
    [Arguments($"<w:customXml w:element=\"thing\">{Chunk}</w:customXml>")]
    public async Task AChunk_IsReadWhereABlockCanStand(string chunk)
    {
        await Reads(chunk + P(R("after")), "[A] [B] [after]");
        await Reads(TableOf(chunk + P(R("after"))), "table(A+B+after)");
        await Reads(TableOf(P(R("before")) + chunk), "table(before+A+B)");
        await Reads(P(R("C") + $"<w:r>{TextBox(chunk + P(R("after")))}</w:r>"), "box([A] [B] [after]) [C]");
        await Reads(P(R("C") + $"<w:r>{VmlTextBox(chunk + P(R("after")))}</w:r>"), "box([A] [B] [after]) [C]");
    }

    [Test]
    public async Task AChunk_IsReadInATableInACell()
    {
        var docx = Document(TableOf(TableOf(Chunk + P("")) + P("")), chunk: html);
        await ReadsAlike(
            docx,
            _ => Describe(_.Elements.OfType<TableElement>().Single().Rows[0].Cells[0].Content),
            "table(A+B+) []");
    }

    // The id a chunk is found by is its own part's: a header's is not the document's.
    [Test]
    public async Task AChunk_IsItsOwnPartsFile()
    {
        var note = P("<w:r><w:footnoteRef/></w:r>") + Chunk + P(R("after"));
        var docx = Document(
            Chunk + P("<w:r><w:footnoteReference w:id=\"1\"/></w:r>"),
            header: Chunk + TableOf(Chunk + P("")) + P(R("after")),
            footnote: note,
            chunk: "<p>STORY</p>");
        await ReadsAlike(docx, _ => Describe(_.Elements), "[body] [1]");
        await ReadsAlike(docx, _ => Describe(_.Header!.Elements), "[header] table(header+) [after]");
        await ReadsAlike(docx, _ => Describe(_.Footnotes.Single().Elements), "[1] [note] [after]");
    }

    [Test]
    [Arguments("text/html")]
    [Arguments("text/html; charset=utf-8")]
    [Arguments("application/xhtml+xml")]
    public async Task APageOfEitherKind_IsRead(string contentType)
    {
        var docx = Document(Chunk + P(R("after")), chunk: html, chunkType: contentType);
        await ReadsAlike(docx, _ => Describe(_.Elements), "[A] [B] [after]");
    }

    // Read as HTML, a file that is not would print its bytes.
    [Test]
    [Arguments("application/rtf")]
    [Arguments("message/rfc822")]
    [Arguments("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")]
    public async Task AFileOfAnotherKind_IsLeftOut(string contentType)
    {
        var docx = Document(Chunk + TableOf(Chunk + P("")), chunk: "bytes", chunkType: contentType);
        await ReadsAlike(docx, _ => Describe(_.Elements), "table()");
    }

    [Test]
    public async Task AChunkWithNoFile_IsLeftOut() =>
        await Reads(TableOf(Chunk + P(R("after"))), "table(after)", chunk: null);

    // The first line of a chunk stands 14pt under what is above it, as each paragraph of it does under the
    // last, and at the top of a page, a cell or a header where nothing is.
    [Test]
    [Arguments(above + Chunk, "above 0/0; A 14/14; B 0/14")]
    [Arguments(Chunk, "A 0/14; B 0/14")]
    [Arguments(pageBreak + Chunk, "A 0/14; B 0/14")]
    [Arguments($"<w:tbl><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc>{Chunk}<w:p/></w:tc></w:tr></w:tbl>", "A 0/14; B 0/14;  0/8")]
    [Arguments($"<w:tbl><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc>{above}{Chunk}<w:p/></w:tc></w:tr></w:tbl>", "above 0/0; A 14/14; B 0/14;  0/8")]
    public async Task AChunk_KeepsItsDistanceFromWhatIsAboveIt(string body, string expected)
    {
        await ReadsAlike(Document(body, chunk: html), _ => Spacing(_.Elements), expected);
        await ReadsAlike(Document(P(""), header: body.Replace(pageBreak, ""), chunk: html), _ => Spacing(_.Header!.Elements), expected);
    }

    // What the first paragraph says of the space over it stands.
    [Test]
    public async Task AChunksOwnMargin_IsKept()
    {
        await Spaces("<p style=\"margin:0\">A</p>", above + Chunk + P(R("C")), "above 0/0; A 0/0; C 0/8");
        await Spaces("<h1>A</h1>", above + Chunk + P(R("C")), "above 0/0; A 14/14; C 0/8");
        await Spaces("<ul><li>A</li></ul>", above + Chunk + P(R("C")), "above 0/0; A 14/14; C 0/8");
        await Spaces("A", above + Chunk + P(R("C")), "above 0/0; A 0/8; C 0/8");
    }

    // A cell that ends in a chunk ends in the chunk's last paragraph, whose own space after it is the cell's
    // edge's; a list's stays.
    [Test]
    public async Task ACellThatEndsInAChunk_EndsInItsLastParagraph()
    {
        await Spaces(html, TableOf(Chunk), "A 0/14; B 0/0");
        await Spaces("<h1>A</h1>", TableOf(Chunk), "A 0/0");
        await Spaces("<ul><li>A</li></ul>", TableOf(Chunk), "A 0/14");
    }

    // A paragraph follows a table as it does everywhere, and an empty file leaves one in its place.
    [Test]
    public async Task AChunkThatEndsInNoParagraph_IsGivenOne()
    {
        const string table = "<table><tr><td>A</td></tr></table>";
        await Reads(Chunk + P(R("after")), "table(A) [] [after]", table);
        await Reads(TableOf(Chunk + P(R("after"))), "table(+after)", table);
        await Reads(TableOf(Chunk), "table()", table);
        await Reads(P(R("before")) + Chunk + P(R("after")), "[before] [] [after]", "");
    }

    // A paragraph and a heading are set as a browser would; loose text, a list and a table as the document's own
    // text is.
    [Test]
    public async Task AChunksListsAndTables_TakeTheLookOfTheDocumentsOwnText()
    {
        const string styles =
            """
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="60" w:line="480" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="C00000"/><w:sz w:val="40"/></w:rPr></w:style>
            """;
        const string chunk = "N <b>n</b><p>P</p><h2>H</h2><table><tr><td>T</td><td><p>Q</p></td></tr></table><ul><li>L</li></ul>";
        var docx = Document(Chunk + P(R("after")), chunk: chunk, styles: styles);
        await ReadsAlike(
            docx,
            _ => string.Join("; ", Paragraphs(_.Elements).Where(paragraph => paragraph.Runs.Count > 0).Select(Look)),
            "N n Calibri 20 C00000; P Times New Roman 12 ; H Times New Roman 18 bold ; T Calibri 20 C00000; Q Times New Roman 12 ; L Calibri 20 C00000; after Calibri 20 C00000");

        var paragraphs = Paragraphs(Parse(docx).Elements).ToList();
        var cell = paragraphs.Single(_ => _.Runs.Text() == "T");
        await Assert.That(cell.Properties.LineSpacingMultiplier).IsEqualTo(2);
        await Assert.That(cell.Properties.SpacingAfterPoints).IsEqualTo(3);
        var loose = paragraphs[0];
        await Assert.That(loose.Properties.LineSpacingMultiplier).IsEqualTo(2);
        await Assert.That(loose.Properties.SpacingAfterPoints).IsEqualTo(14);
    }

    // A table style bolds the paragraphs of a chunk in its cells, but not a table of the chunk's own, which
    // stands outside the style.
    [Test]
    public async Task AChunksParagraphs_TakeTheWeightOfTheTableAroundThem()
    {
        const string styles =
            """
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
            <w:style w:type="table" w:styleId="Heavy"><w:name w:val="Heavy"/><w:rPr><w:b/></w:rPr></w:style>
            """;
        const string chunk = "N<p>P</p><table><tr><td>T</td></tr></table>";
        var body = TableOf(Chunk + P("")).Replace("<w:tblPr/>", "<w:tblPr><w:tblStyle w:val=\"Heavy\"/></w:tblPr>");
        await ReadsAlike(
            Document(body, chunk: chunk, styles: styles),
            _ => string.Join("; ", Paragraphs(_.Elements).Where(paragraph => paragraph.Runs.Count > 0).Select(paragraph => $"{paragraph.Runs.Text()} {paragraph.Runs[0].Properties.Bold}")),
            "N True; P True; T False");
    }

    const string aligned = "Loose<p>P</p><h2>H</h2><div>Div</div><pre>Pre</pre><p align=left>Left</p><p style=\"text-align:left\">Said</p>";

    // How the paragraphs of a chunk stand by the table style around them and by the document's Normal, as Word 16
    // drew them (_probe_htmlregion, _probe_htmldefaults, _probe_htmlnormal and _probe_htmlleft, 2026-12-27). A
    // <p>, a heading and a <pre> are to the left whatever Normal is, and so stand as the style says where Normal is
    // to the left too, even where the markup says so. A Normal that says left itself stands over the style.
    [Test]
    [Arguments("First", "", "Loose Center; P Center; H Center; Div Center; Pre Center; Left Center; Said Center; Item Center; Cell Left; Mid Center")]
    [Arguments("Right", "", "Loose Right; P Right; H Right; Div Right; Pre Right; Left Right; Said Right; Item Right; Cell Left; Mid Center")]
    [Arguments("Right", "left", "Loose Left; P Left; H Left; Div Left; Pre Left; Left Left; Said Left; Item Left; Cell Left; Mid Center")]
    public async Task AChunksParagraphs_AreAlignedAsTheTableAroundThem(string style, string normal, string expected)
    {
        var body = TableOf(Chunk + P("")).Replace("<w:tblPr/>", $"""<w:tblPr><w:tblStyle w:val="{style}"/><w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr>""");
        await ReadsAlike(
            Document(body, chunk: $"{aligned}<ul><li>Item</li></ul><table><tr><td>Cell</td></tr></table><center>Mid</center>", styles: AlignedStyles(normal)),
            Alignments,
            expected);
    }

    [Test]
    public Task AChunksParagraphs_KeepTheLeft_WhereNormalIsAlignedRight() =>
        ReadsAlike(
            Document(Chunk + P(""), chunk: $"{aligned}<table><tr><td>Cell</td></tr></table><center>Mid</center>", styles: AlignedStyles("right")),
            Alignments,
            "Loose Right; P Left; H Left; Div Right; Pre Left; Left Left; Said Left; Cell Right; Mid Center");

    static string Alignments(ParsedDocument document) =>
        string.Join("; ", Paragraphs(document.Elements).Where(_ => _.Runs.Text().Trim() != "").Select(_ => $"{_.Runs.Text().Trim()} {_.Properties.Alignment}"));

    static string AlignedStyles(string normal)
    {
        var alignment = normal == "" ? "" : $"""<w:pPr><w:jc w:val="{normal}"/></w:pPr>""";
        return $"""
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>{alignment}</w:style>
                <w:style w:type="table" w:styleId="Right"><w:name w:val="Right"/><w:pPr><w:jc w:val="right"/></w:pPr></w:style>
                <w:style w:type="table" w:styleId="First"><w:name w:val="First"/><w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="center"/></w:pPr></w:tblStylePr></w:style>
                """;
    }

    static string TableOf(string content) =>
        Table($"<w:tr>{Cell(content)}</w:tr>");

    static Task Reads(string body, string expected, string? chunk = html) =>
        ReadsAlike(Document(body, chunk: chunk), _ => Describe(_.Elements), expected);

    static Task Spaces(string chunk, string body, string expected) =>
        ReadsAlike(Document(body, chunk: chunk), _ => Spacing(_.Elements), expected);

    // Each paragraph with the space before and after it.
    static string Spacing(IEnumerable<DocumentElement> elements) =>
        string.Join("; ", Paragraphs(elements).Select(_ => $"{_.Runs.Text()} {_.Properties.SpacingBeforePoints:0}/{_.Properties.SpacingAfterPoints:0}"));

    static string Look(ParagraphElement paragraph)
    {
        var properties = paragraph.Runs[0].Properties;
        var bold = properties.Bold ? " bold" : "";
        return $"{paragraph.Runs.Text()} {properties.FontFamily} {properties.FontSizePoints:0}{bold} {properties.ColorHex}";
    }

    static IEnumerable<ParagraphElement> Paragraphs(IEnumerable<DocumentElement> elements) =>
        elements.SelectMany(_ => _ switch
        {
            ParagraphElement paragraph => [paragraph],
            TableElement table => table.Rows.SelectMany(row => row.Cells).SelectMany(cell => Paragraphs(cell.Content)),
            _ => []
        });
}
