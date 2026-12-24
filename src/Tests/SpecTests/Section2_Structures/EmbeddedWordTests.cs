using static EmbeddedFile;

/// <summary>
/// A Word file embedded in a document (<c>w:altChunk</c>) prints its content, in the look Word gives it. The
/// lines here are what Word 16 printed of the same files, read off its XPS (2026-12-24).
/// </summary>
public class EmbeddedWordTests
{
    // The document's text is Calibri 16 in red, 5pt apart; a file's Georgia 9 in green, 20pt and half a line.
    static readonly string documentStyles = Defaults(Font("Calibri") + Size(16), After(5)) + Normal(Color("C00000"));
    static readonly string fileStyles = Defaults(Font("Georgia") + Size(9), After(20, 360)) + Normal(Color("00A000"));

    [Test]
    public async Task AStyleBothHave_IsTheDocuments()
    {
        var file = Document(
            InStyle("Other", "sameName") + InStyle("Same", "sameId") + InStyle("Case", "case") + InStyle("Child", "basedOnShared"),
            fileStyles +
            Style("Other", "Shared", run: Size(30)) +
            Style("Same", "FilesName", run: Size(31)) +
            Style("Case", "SHOUTED", run: Size(32)) +
            Style("Child", "Child", run: "<w:b/>", basedOn: "Other"));
        var styles = documentStyles +
                     Style("X1", "Shared", run: Size(20)) +
                     Style("Same", "DocumentsName", run: Size(21)) +
                     Style("Loud", "Shouted", run: Size(22));
        await Prints(
            Document(P("before") + Chunk + P("after"), styles, file: file),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 115.9 Calibri 20 C00000 sameName
            1 72.1 154.3 Georgia 31 00A000 sameId
            1 72.1 228.2 Georgia 32 00A000 case
            1 72.1 301.4 Georgia bold 30 00A000 basedOnShared
            1 72.1 360.3 Calibri 16 C00000 after
            """);
        await Prints(
            Document(P("before") + Matched + P("after"), styles, file: file),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 124.3 Georgia 30 00A000 sameName
            1 72.1 195.8 Georgia 31 00A000 sameId
            1 72.1 270.2 Georgia 32 00A000 case
            1 72.1 342.9 Georgia bold 30 00A000 basedOnShared
            1 72.1 402.3 Calibri 16 C00000 after
            """);
    }

    // A style of Word's own is known by its name whatever the case.
    [Test]
    public async Task AHeading_IsTheDocuments()
    {
        var file = Document(InStyle("H", "head"), fileStyles + Style("H", "Heading 1", run: Size(30)));
        var docx = Document(Chunk, documentStyles + Style("Heading1", "heading 1", run: Size(20)), file: file);
        await Assert.That(Texts(docx)).IsEqualTo("head Calibri 20 C00000");
    }

    [Test]
    public async Task AStyleTheFileDoesNotDefine_IsNone()
    {
        const string body = "<w:p><w:pPr><w:pStyle w:val=\"Shared\"/></w:pPr><w:r><w:t>undefined</w:t></w:r></w:p>";
        var styles = documentStyles + Style("Shared", "Shared", run: Size(30));
        await Assert.That(Texts(Document(Chunk, styles, file: Document(body, fileStyles)))).IsEqualTo("undefined Calibri 16 C00000");
        await Assert.That(Texts(Document(Chunk, styles, file: Document(body)))).IsEqualTo("undefined Calibri 16 C00000");
    }

    // The first file's look of a style is the document's for a second file, though the first was read in its own.
    [Test]
    public async Task AStyleOfOneFile_IsTheNextFilesToo()
    {
        var first = Document(InStyle("Own", "first") + P("n1"), fileStyles + Style("Own", "Own", run: Size(30)));
        var second = Document(InStyle("Own", "second") + P("n2"), fileStyles + Style("Own", "Own", run: Size(12)));
        const string last = "<w:altChunk r:id=\"second\"/>";
        await Assert.That(Texts(Document(Chunk + last, documentStyles, file: first, second: second)))
            .IsEqualTo("first Georgia 30 00A000; n1 Calibri 16 C00000; second Georgia 30 00A000; n2 Calibri 16 C00000");
        await Assert.That(Texts(Document(Matched + last, documentStyles, file: first, second: second)))
            .IsEqualTo("first Georgia 30 00A000; n1 Georgia 9 00A000; second Georgia 30 00A000; n2 Calibri 16 C00000");
    }

    // The file's last paragraph is the document's to format, in the file's look, unless it says itself.
    [Test]
    public async Task TheLastParagraphOfAFileInItsOwnLook_IsFormattedByTheDocument()
    {
        string Last(string paragraph) =>
            P("first", After(11)) + paragraph;

        var file = Document(Last(InStyle("Own", "own")), fileStyles + Style("Own", "Own", After(17) + "<w:jc w:val=\"center\"/>", "<w:i/>"));
        await Prints(
            Document(P("before") + Matched + P("after"), documentStyles, file: file),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 105.1 Georgia 9 00A000 first
            1 297.3 126.1 Georgia italic 9 00A000 own
            1 72.1 160.9 Calibri 16 C00000 after
            """);
        file = Document(Last(P("direct", After(33) + "<w:ind w:left=\"1000\"/><w:jc w:val=\"right\"/>", Size(40))), fileStyles);
        await Prints(
            Document(P("before") + Matched + P("after"), documentStyles, file: file),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 105.1 Georgia 9 00A000 first
            1 437.8 154.3 Georgia 40 00A000 direct
            1 72.1 211.9 Calibri 16 C00000 after
            """);
    }

    static string TableOf(string style, params string[] cells)
    {
        var rows = string.Concat(cells.Select(_ => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr>{_}</w:tc></w:tr>"));
        return $"<w:tbl><w:tblPr><w:tblStyle w:val=\"{style}\"/><w:tblW w:w=\"6000\" w:type=\"dxa\"/><w:tblLook w:firstRow=\"1\" w:noVBand=\"1\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid>{rows}</w:tbl>";
    }

    const string tableNormal = "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>";

    static string TableStyle(string id, string name, string run, int after, int edge = 4, string color = "FF0000", string margins = "", string fill = "00FFFF")
    {
        var edges = string.Concat(new[] {"top", "left", "bottom", "right", "insideH", "insideV"}.Select(_ => $"<w:{_} w:val=\"single\" w:sz=\"{edge}\" w:space=\"0\" w:color=\"{color}\"/>"));
        var first = $"<w:tblStylePr w:type=\"firstRow\"><w:tcPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"{fill}\"/></w:tcPr></w:tblStylePr>";
        return Style(id, name, After(after), run, "TableNormal", "table", $"<w:tblPr><w:tblBorders>{edges}</w:tblBorders>{margins}</w:tblPr>{first}");
    }

    // A style of the file's own says what its document defaults come to, and so stands above a table style of
    // the document's, only where the document's defaults are not the same.
    [Test]
    [Arguments("Georgia", 9, 30, "own Georgia 9 0000FF bold italic 30")]
    [Arguments("Calibri", 16, 2, "own Calibri 24 0000FF bold italic 1")]
    public async Task AFilesDefaults_GoWithItsOwnStyles(string font, int size, int after, string own)
    {
        var file = Document(P("c1") + InStyle("Own", "own") + P("c2"), Defaults(Font(font) + Size(size), After(after)) + Normal() + Style("Own", "Own", run: "<w:i/>"));
        var styles = Defaults(Font("Calibri") + Size(16), After(2)) + Normal() + tableNormal + TableStyle("Loud", "Loud", "<w:b/>" + Size(24) + Color("0000FF"), 1);
        const string text = "Calibri 24 0000FF bold 1";
        await Assert.That(Paragraphs(Document(TableOf("Loud", P("h1") + Chunk + P("h2")), styles, file: file)))
            .IsEqualTo($"h1 {text}; c1 {text}; {own}; c2 {text}; h2 {text}");
    }

    // A table style both have: the edges and the shading are the document's either way, and the text's look the
    // file's own where it asks for that.
    [Test]
    public async Task ATableStyleBothHave_DrawsAsTheDocuments()
    {
        var file = Document(
            TableOf("Shared", P("s1"), P("s2")) + P("x") + TableOf("Mine", P("o1")) + P("last"),
            Defaults(Font("Georgia") + Size(9), After(30)) + Normal() + tableNormal.Replace("108", "400") +
            TableStyle("Shared", "Shared Table", Size(14) + Color("008000"), 2, 48, "00FF00", fill: "FFFF00") +
            TableStyle("Mine", "Own Table", Size(20) + Color("800080"), 4, 48, "0000FF", fill: "FF00FF"));
        var styles = Defaults(Font("Calibri") + Size(16), After(5)) + Normal() + tableNormal + TableStyle("Shared", "Shared Table", Size(24) + Color("800000") + "<w:b/>", 12, 24);
        var docx = Document(Chunk, styles, file: file);
        await Assert.That(Paragraphs(docx))
            .IsEqualTo("s1 Calibri 24 800000 bold 12; s2 Calibri 24 800000 bold 12; x Calibri 16  5; o1 Georgia 20 800080 4; last Calibri 16  5");
        await Assert.That(Edges(docx)).IsEqualTo("3 FF0000 00FFFF 5.4; 6 0000FF FF00FF 5.4");

        docx = Document(Matched, styles, file: file);
        await Assert.That(Paragraphs(docx))
            .IsEqualTo("s1 Georgia 14 008000 2; s2 Georgia 14 008000 2; x Georgia 9  30; o1 Georgia 20 800080 4; last Georgia 9  5");
        await Assert.That(Edges(docx)).IsEqualTo("3 FF0000 00FFFF 5.4; 6 0000FF FF00FF 5.4");
    }

    // The left edge, the first row's shading and the left margin of each table's first cell.
    static string Edges(byte[] docx) =>
        string.Join(
            "; ",
            WrappedContent.Parse(docx).Elements.OfType<TableElement>().Select(_ =>
            {
                var cell = _.Rows[0].Cells[0].Properties;
                var edge = _.Properties.DefaultBorders!.Left;
                return string.Create(CultureInfo.InvariantCulture, $"{edge.WidthPoints:0.##} {edge.ColorHex} {cell.BackgroundColorHex} {(cell.Padding ?? _.Properties.DefaultCellPadding).Left:0.##}");
            }));

    static string ListOf(string nsid, string text, int indent = 720, string format = "decimal", string more = "", string link = "") =>
        $"""
         <w:abstractNum w:abstractNumId="0"><w:nsid w:val="{nsid}"/><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{format}"/>{link}<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{indent}" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>{more}
         """;

    // Two lists are the same by the w:nsid that goes with a list through every copy of its document. An item
    // keeps the format its own file gives it, its text in the document's look.
    [Test]
    public async Task AListTheDocumentHasToo_GoesOnCounting()
    {
        var body = Item("h1", 1) + Item("h2", 1) + Chunk + Item("h3", 1);
        var items = Item("c1", 1) + Item("c2", 1) + P("text") + Item("c3", 1);
        var numbering = ListOf("AAAA0001", "%1.");
        await Prints(
            Document(body, documentStyles, numbering, file: Document(items, fileStyles, numbering)),
            """
            1 90.1 87.7 Calibri 16 C00000 1.h1
            1 90.1 112.3 Calibri 16 C00000 2.h2
            1 90.1 136.3 Calibri 16 C00000 3.c1
            1 90.1 185.6 Calibri 16 C00000 4.c2
            1 72.1 235.4 Calibri 16 C00000 text
            1 90.1 259.4 Calibri 16 C00000 5.c3
            1 90.1 309.2 Calibri 16 C00000 6.h3
            """);
        await Prints(
            Document(body, documentStyles, numbering, file: Document(items, fileStyles, ListOf("BBBB0002", "(%1)", 1440))),
            """
            1 90.1 87.7 Calibri 16 C00000 1.h1
            1 90.1 112.3 Calibri 16 C00000 2.h2
            1 126.1 136.3 Calibri 16 C00000 (1)c1
            1 126.1 185.6 Calibri 16 C00000 (2)c2
            1 72.1 235.4 Calibri 16 C00000 text
            1 126.1 259.4 Calibri 16 C00000 (3)c3
            1 90.1 309.2 Calibri 16 C00000 3.h3
            """);
    }

    [Test]
    public async Task TwoFilesOfOneList_CountOnTogether()
    {
        var file = Document(Item("l1", 1) + Item("l2", 1), fileStyles, ListOf("BBBB0002", "(%1)"));
        var docx = Document(Chunk + P("between") + "<w:altChunk r:id=\"second\"/>", documentStyles, file: file, second: file);
        await Assert.That(Labels(docx)).IsEqualTo("(1)l1; (2)l2; between; (3)l1; (4)l2");
    }

    // A numbering of a list that starts again does so once, whichever file is the first to use it.
    [Test]
    public async Task ANumberingThatStartsAgain_DoesSoOnce()
    {
        var numbering = ListOf("AAAA0001", "%1.", more: "<w:num w:numId=\"2\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"1\"/></w:lvlOverride></w:num>");
        var file = Document(Item("c1", 1) + Item("c2", 2) + Item("c3", 1), numbering: numbering);
        var docx = Document(Item("h1", 1) + Chunk + Item("h2", 1) + Item("h3", 2), documentStyles, numbering, file: file);
        await Assert.That(Labels(docx)).IsEqualTo("1.h1; 2.c1; 1.c2; 2.c3; 3.h2; 4.h3");
    }

    // A paragraph numbered by a style both have is labelled as the document's style is, at the indent its own
    // file gives it. An item of that list by itself has lost the list with the style, unless the document has
    // the list as well.
    [Test]
    public async Task AListTiedToAStyle_GoesWithTheStyle()
    {
        const string link = "<w:pStyle w:val=\"ListBullet\"/>";
        var listed = Style("ListBullet", "List Bullet", "<w:numPr><w:numId w:val=\"1\"/></w:numPr>");
        byte[] File(string nsid) =>
            Document(
                InStyle("ListBullet", "b1") + Item("direct", 1) + InStyle("ListBullet", "b2") + P("last"),
                fileStyles + listed,
                ListOf(nsid, "&lt;%1&gt;", 900, link: link));

        var numbering = ListOf("AAAA0001", "%1)", 1800, "upperLetter", link: link);
        await Prints(
            Document(P("before") + Chunk + P("after"), documentStyles + listed, numbering, file: File("BBBB0009")),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 99.1 111.7 Calibri 16 C00000 A)b1
            1 99.1 160.9 Calibri 16 C00000 direct
            1 99.1 210.2 Calibri 16 C00000 B)b2
            1 72.1 260.0 Calibri 16 C00000 last
            1 72.1 284.6 Calibri 16 C00000 after
            """);
        await Prints(
            Document(P("before") + Matched + P("after"), documentStyles + listed, numbering, file: File("BBBB0009")),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 99.1 105.1 Georgia 9 00A000 A)b1
            1 99.1 140.5 Georgia 9 00A000 direct
            1 99.1 175.9 Georgia 9 00A000 B)b2
            1 72.1 211.3 Georgia 9 00A000 last
            1 72.1 233.6 Calibri 16 C00000 after
            """);
        await Assert.That(Labels(Document(Chunk, documentStyles + listed, numbering, file: File("AAAA0001")))).IsEqualTo("A)b1; B)direct; C)b2; last");

        // Nor does a style that numbers nothing in the document, whose paragraphs keep the indent
        await Prints(
            Document(P("before") + Chunk + P("after"), documentStyles + Style("ListBullet", "List Bullet"), file: File("BBBB0009")),
            """
            1 72.1 87.7 Calibri 16 C00000 before
            1 99.1 111.7 Calibri 16 C00000 b1
            1 99.1 160.9 Calibri 16 C00000 direct
            1 99.1 210.2 Calibri 16 C00000 b2
            1 72.1 260.0 Calibri 16 C00000 last
            1 72.1 284.6 Calibri 16 C00000 after
            """);
    }

    [Test]
    [Arguments(Chunk)]
    [Arguments(Matched)]
    public async Task Notes_AreNumberedWithTheDocuments_InItsLook(string chunk)
    {
        static string Reference(string kind, int id) =>
            $"<w:r><w:{kind}Reference w:id=\"{id}\"/></w:r>";

        static string Note(string kind, int id, string text) =>
            $"<w:{kind} w:id=\"{id}\"><w:p><w:r><w:{kind}Ref/></w:r><w:r><w:t>{text}</w:t></w:r></w:p></w:{kind}>";

        static string Cites(string text, params string[] references) =>
            $"<w:p><w:r><w:t>{text}</w:t></w:r>{string.Concat(references)}</w:p>";

        var file = Document(
            Cites("file", Reference("footnote", 1), Reference("footnote", 2), Reference("endnote", 1)) + P("last"),
            fileStyles,
            footnotes: Note("footnote", 1, "F1") + Note("footnote", 2, "F2") + Note("footnote", 3, "uncited"),
            endnotes: Note("endnote", 1, "FE"));
        var docx = Document(
            Cites("one", Reference("footnote", 1)) + chunk + Cites("two", Reference("footnote", 2), Reference("endnote", 1)),
            documentStyles,
            footnotes: Note("footnote", 1, "D1") + Note("footnote", 2, "D2"),
            endnotes: Note("endnote", 1, "DE"),
            file: file);
        var parsed = WrappedContent.Parse(docx);
        await Assert.That(WrappedContent.Describe(parsed.Elements)).IsEqualTo("[one|1] [file|2|3|i] [last] [two|4|ii]");
        await Assert.That(string.Join(' ', parsed.Footnotes.Select(_ => WrappedContent.Describe(_.Elements)))).IsEqualTo("[1|D1] [2|F1] [3|F2] [4|D2]");
        await Assert.That(string.Join(' ', parsed.Endnotes.Select(_ => WrappedContent.Describe(_.Elements)))).IsEqualTo("[i|FE] [ii|DE]");
        var look = ((ParagraphElement) parsed.Footnotes[1].Elements[0]).Runs[1].Properties;
        await Assert.That($"{look.FontFamily} {look.FontSizePoints}").IsEqualTo("Calibri 16");
    }

    static string SectionOf(int width, int height, string header = "", string type = "nextPage") =>
        $"<w:sectPr>{(header == "" ? "" : $"<w:headerReference w:type=\"default\" r:id=\"{header}\"/>")}<w:type w:val=\"{type}\"/><w:pgSz w:w=\"{width}\" w:h=\"{height}\"/><w:pgMar w:top=\"1000\" w:right=\"1000\" w:bottom=\"1000\" w:left=\"2000\" w:header=\"500\" w:footer=\"500\" w:gutter=\"0\"/></w:sectPr>";

    static readonly string withHeader = Letter.Replace("<w:sectPr>", "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"h1\"/>");

    // A file of one section leaves its page behind, header and all.
    [Test]
    public async Task AFileOfOneSection_TakesTheDocumentsPage()
    {
        var file = Document(P("c1"), fileStyles, section: SectionOf(15840, 12240, "h1"), headers: [P("FILE")]);
        var docx = Document(P("before") + Chunk + P("after"), documentStyles, section: withHeader, headers: [P("DOCUMENT")], file: file);
        await Prints(
            docx,
            """
            1 72.1 51.6 Calibri 16 C00000 DOCUMENT
            1 72.1 87.7 Calibri 16 C00000 before
            1 72.1 112.3 Calibri 16 C00000 c1
            1 72.1 136.9 Calibri 16 C00000 after
            """);
        await Assert.That(Pages(docx)).IsEqualTo("612x792");
    }

    // One of several makes a section on Word's own page of what stands above its first break, with both
    // headers, and what follows its last goes on in the document's.
    [Test]
    public async Task AFileOfSeveralSections_DividesTheDocuments()
    {
        var file = Document(
            P("c1") + EndOf(SectionOf(15840, 12240, "h1"), "c2") + P("c3"),
            fileStyles,
            section: SectionOf(10000, 9000, "h2"),
            headers: [P("FILE1"), P("FILE2")]);
        var docx = Document(P("before") + Chunk + P("after"), documentStyles, section: withHeader, headers: [P("DOCUMENT")], file: file);
        await Prints(
            docx,
            """
            1 72.1 51.0 Calibri 16 C00000 DOCUMENT
            1 72.1 100.3 Calibri 16 C00000 FILE1
            1 72.1 124.9 Calibri 16 C00000 before
            1 72.1 149.5 Calibri 16 C00000 c1
            1 72.1 173.5 Calibri 16 C00000 c2
            2 72.1 51.6 Calibri 16 C00000 DOCUMENT
            2 72.1 100.9 Calibri 16 C00000 FILE1
            2 72.1 125.5 Calibri 16 C00000 c3
            2 72.1 150.1 Calibri 16 C00000 after
            """);
        await Assert.That(Pages(docx)).IsEqualTo("595x842 612x792");
    }

    // Only the section the file stands in is divided, and a header in the file is the document's to set even in
    // a file read in its own look.
    [Test]
    public async Task AFileOfSeveralSections_StandsInOneOfTheDocuments()
    {
        var file = Document(P("c1") + EndOf(SectionOf(15840, 12240, "h1"), "c2") + P("c3"), fileStyles, section: SectionOf(10000, 9000), headers: [P("FILE")]);
        var docx = Document(
            P("before") + EndOf(SectionOf(14000, 9000, "h1"), "break") + P("host2") + Matched + P("after") + EndOf(SectionOf(9500, 9000), "break2") + P("end"),
            documentStyles,
            headers: [P("DOCUMENT")],
            file: file);
        await Prints(
            docx,
            """
            1 100.3 40.9 Calibri 16 C00000 DOCUMENT
            1 100.3 65.5 Calibri 16 C00000 before
            1 100.3 90.1 Calibri 16 C00000 break
            2 72.1 51.0 Calibri 16 C00000 FILE
            2 72.1 87.7 Calibri 16 C00000 host2
            2 72.1 105.1 Georgia 9 00A000 c1
            2 72.1 140.5 Georgia 9 00A000 c2
            3 100.3 40.9 Calibri 16 C00000 FILE
            3 100.3 58.9 Georgia 9 00A000 c3
            3 100.3 81.2 Calibri 16 C00000 after
            3 100.3 105.8 Calibri 16 C00000 break2
            4 72.1 51.6 Calibri 16 C00000 FILE
            4 72.1 87.7 Calibri 16 C00000 end
            """);
        await Assert.That(Pages(docx)).IsEqualTo("700x450 595x842 475x450 612x792");
    }

    // A section that starts on the page the last ended on cannot where the file leaves it another size.
    [Test]
    public async Task AContinuousSectionAFileDivides_StartsAPage()
    {
        var file = Document(P("c1") + EndOf(SectionOf(9000, 8000), "c2") + P("c3"), fileStyles, section: SectionOf(9000, 8000));
        await Prints(
            Document(
                P("first") + EndOf(SectionOf(12240, 15840), "break") + P("before") + Chunk + P("after"),
                documentStyles,
                section: SectionOf(12240, 15840, type: "continuous"),
                file: file),
            """
            1 100.3 65.5 Calibri 16 C00000 first
            1 100.3 90.1 Calibri 16 C00000 break
            2 72.1 87.7 Calibri 16 C00000 before
            2 72.1 112.3 Calibri 16 C00000 c1
            2 72.1 136.9 Calibri 16 C00000 c2
            3 100.3 65.5 Calibri 16 C00000 c3
            3 100.3 90.1 Calibri 16 C00000 after
            """);
    }

    static string Pages(byte[] docx) =>
        string.Join(' ', LayOut(docx).Pages.Select(_ => string.Create(CultureInfo.InvariantCulture, $"{_.Settings.WidthPoints:0}x{_.Settings.HeightPoints:0}")));

    [Test]
    public async Task AFile_IsReadWhereABlockCanStand()
    {
        var file = Document(P("A") + "<w:tbl><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" + P("C"));
        async Task Reads(string body, string expected) =>
            await WrappedContent.ReadsAlike(Document(body, file: file), _ => WrappedContent.Describe(_.Elements), expected);

        await Reads(Chunk + P("after"), "[A] table(B) [C] [after]");
        await Reads($"<w:sdt><w:sdtContent>{Chunk}</w:sdtContent></w:sdt>" + P("after"), "[A] table(B) [C] [after]");
        await Reads(P("one") + $"<w:p><w:r>{WrappedContent.TextBox(Chunk)}</w:r></w:p>".Replace("<w:drawing>", "<w:drawing xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"), "[one] box([A] table(B) [C]) []");
        await Reads($"<w:tbl><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc>{Chunk}</w:tc></w:tr></w:tbl>", "table(A+C)");

        var header = Document(P("body"), section: withHeader, headers: [Chunk + P("after")], file: file);
        await WrappedContent.ReadsAlike(header, _ => WrappedContent.Describe(_.Header!.Elements), "[A] table(B) [C] [after]");
    }

    // A file with nothing in it leaves a paragraph where it stands, as one that is no bytes at all does.
    [Test]
    public async Task AnEmptyFile_LeavesAParagraph()
    {
        await Assert.That(Labels(Document(P("a") + Chunk + P("b"), file: Document("")))).IsEqualTo("a; ; b");
        await Assert.That(Labels(Document(P("a") + Chunk + P("b"), file: []))).IsEqualTo("a; ; b");
    }

    // A page break that ends the file is not the document's last.
    [Test]
    public async Task APageBreakThatEndsAFile_StartsAPage()
    {
        var file = Document(P("c") + "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>");
        await Assert.That(WrappedContent.Describe(WrappedContent.Parse(Document(Chunk + P("after"), file: file)).Elements)).IsEqualTo("[c] page [after]");
    }

    // Word opens a file in one part of XML as application/xml, and calls the document corrupt for a template or
    // a file with macros, which hold the same.
    [Test]
    [Arguments("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")]
    [Arguments("application/vnd.openxmlformats-officedocument.wordprocessingml.template")]
    [Arguments("application/vnd.ms-word.document.macroEnabled.12")]
    [Arguments("application/vnd.ms-word.template.macroEnabledTemplate.12")]
    public async Task EachKindOfWordFile_IsRead(string type) =>
        await Assert.That(Labels(Document(Chunk, file: Document(P("read")), fileType: type))).IsEqualTo("read");

    [Test]
    public async Task AFileInOnePartOfXml_IsRead()
    {
        const string flat =
            """
            <?xml version="1.0"?><?mso-application progid="Word.Document"?>
            <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
            <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>
            <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="image" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships></pkg:xmlData></pkg:part>
            <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:t>flat</w:t></w:r><w:r>PICTURE</w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part>
            <pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==</pkg:binaryData></pkg:part>
            </pkg:package>
            """;
        var file = Encoding.UTF8.GetBytes(flat.Replace("PICTURE", WrappedContent.Picture));
        var docx = Document(Chunk, file: file, fileType: "application/xml");
        await WrappedContent.ReadsAlike(docx, _ => WrappedContent.Describe(_.Elements), "[flat|picture]");
    }

    [Test]
    public async Task AFileInAFile_IsRead()
    {
        var inner = Document(P("inner"), fileStyles);
        var middle = Document(P("one") + Chunk + P("two"), fileStyles, file: inner);
        await Assert.That(Texts(Document(P("before") + Chunk + P("after"), documentStyles, file: middle)))
            .IsEqualTo("before Calibri 16 C00000; one Calibri 16 C00000; inner Calibri 16 C00000; two Calibri 16 C00000; after Calibri 16 C00000");
    }

    // Files in files go no deeper than EmbeddedBudget.MaxDepth, and the document around them is read whole.
    [Test]
    public async Task FilesInFiles_AreBounded()
    {
        var file = Document(P("0"));
        for (var i = 1; i <= 40; i++)
        {
            file = Document(P($"{i}") + Chunk, file: file);
        }

        await Assert.That(Labels(Document(P("before") + Chunk + P("after"), file: file)))
            .IsEqualTo("before; 40; 39; 38; 37; 36; 35; 34; 33; 32; 31; 30; 29; 28; 27; 26; 25; after");
    }

    // A file of ten that each embed the next ten comes to more than there is room for, long before the end of
    // the ten million its few kilobytes stand for.
    [Test]
    public async Task FilesThatMultiply_AreBounded()
    {
        var file = Document(P("0"));
        for (var i = 0; i < 7; i++)
        {
            file = Document(string.Concat(Enumerable.Repeat(Chunk, 10)), file: file);
        }

        var parsed = WrappedContent.Parse(Document(P("before") + Chunk + P("after"), file: file));
        await Assert.That(parsed.Elements.Count).IsBetween(3, 20_000);
        await Assert.That(((ParagraphElement) parsed.Elements[^1]).Runs.Text()).IsEqualTo("after");
    }

    // Whatever is wrong with a file, the document prints without it, and counts and names nothing of it.
    [Test]
    public async Task ADamagedFile_IsLeftOut()
    {
        var numbering = ListOf("AAAA0001", "%1.");
        var good = Document(string.Concat(Enumerable.Range(0, 400).Select(_ => Item($"item {_}", 1))), fileStyles, numbering);
        byte[][] files =
        [
            good[..(good.Length / 2)],
            good[(good.Length / 3)..],
            [.. "PK\u0003\u0004"u8, .. new byte[200]],
            [.. "nothing of the kind"u8],
            [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, .. new byte[600]],
            .. Spoiled(good)
        ];
        foreach (var file in files)
        {
            var docx = Document(Item("one", 1) + Chunk + Item("two", 1), documentStyles, numbering, file: file);
            await Assert.That(Labels(docx)).IsEqualTo("1.one; 2.two");
        }
    }

    // The file with its document's XML cut short and with no document at all.
    static IEnumerable<byte[]> Spoiled(byte[] docx)
    {
        foreach (var cut in new[] {true, false})
        {
            var stream = new MemoryStream();
            stream.Write(docx);
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
            {
                var entry = archive.Entries.Single(_ => _.FullName.EndsWith("document.xml", StringComparison.Ordinal));
                if (cut)
                {
                    using var content = entry.Open();
                    content.SetLength(content.Length * 3 / 4);
                }
                else
                {
                    entry.Delete();
                }
            }

            yield return stream.ToArray();
        }
    }

    // The runs of a file are not the document's own text, which is what an editor would write to.
    [Test]
    public async Task AFilesText_HasNoPlaceInTheDocument()
    {
        using var stream = new MemoryStream(Document(P("before") + Chunk + P("after"), file: Document(P("file"))));
        var parsed = new DocumentParser(captureSources: true).Parse(stream);
        var sources = parsed.Elements.OfType<ParagraphElement>().Select(_ => $"{_.Runs.Text()} {_.Source} {_.Runs[0].Source?.Run}");
        await Assert.That(string.Join("; ", sources)).IsEqualTo("before 0 0; file  ; after 1 1");
    }

    // A theme's colours and fonts are the document's, in the file's own look too, and in its shapes: Word
    // printed the file's text and rectangles in the document's accent whichever way they name it.
    [Test]
    [Arguments(Chunk)]
    [Arguments(Matched)]
    public async Task AFilesTheme_IsTheDocuments(string chunk)
    {
        const string accent = "<a:schemeClr val=\"accent1\"/>";
        static string Rectangle(int left, string fill, string style = "") =>
            $"<wps:wsp><wps:cNvPr id=\"{left}\" name=\"r\"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"{left}\" y=\"0\"/><a:ext cx=\"635000\" cy=\"635000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{fill}</wps:spPr>{style}<wps:bodyPr/></wps:wsp>";

        const string frame = "<a:off x=\"0\" y=\"0\"/><a:ext cx=\"1905000\" cy=\"635000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"1905000\" cy=\"635000\"/>";
        var rectangles =
            Rectangle(1, $"<a:solidFill>{accent}</a:solidFill>") +
            Rectangle(1270000, "", $"<wps:style><a:lnRef idx=\"0\">{accent}</a:lnRef><a:fillRef idx=\"1\">{accent}</a:fillRef><a:effectRef idx=\"0\">{accent}</a:effectRef><a:fontRef idx=\"minor\"/></wps:style>");
        var group =
            $"""
             <w:p><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
             <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1905000" cy="635000"/><wp:wrapNone/><wp:docPr id="7" name="box"/><wp:cNvGraphicFramePr/>
             <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>{frame}</a:xfrm></wpg:grpSpPr>{rectangles}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>
             """;
        var file = Document(P("text", run: "<w:color w:val=\"000000\" w:themeColor=\"accent1\"/>") + group + P("last"), theme: "112233");

        var elements = WrappedContent.Parse(Document(chunk + P("after"), file: file, theme: "ABCDEF")).Elements;
        await Assert.That(elements.OfType<ParagraphElement>().First().Runs[0].Properties.ColorHex).IsEqualTo("ABCDEF");
        await Assert.That(string.Join(' ', elements.OfType<FloatingShapeElement>().Select(_ => _.FillColorHex))).IsEqualTo("ABCDEF ABCDEF");
    }

    // A caption keeps being one in the file's own look, which is written over the document's Normal.
    [Test]
    [Arguments(Chunk)]
    [Arguments(Matched)]
    public async Task AFilesCaption_IsStillOne(string chunk)
    {
        var caption = Style("Caption", "caption", run: Size(30));
        var file = Document(InStyle("Caption", "Figure") + P("last"), fileStyles + caption);
        var docx = Document(chunk + P("after"), documentStyles + caption, file: file);
        await Assert.That(DocumentExportHelpers.IsCaption(WrappedContent.Parse(docx).Elements[0])).IsTrue();
    }

    static string Texts(byte[] docx) =>
        string.Join("; ", All(docx).Select(_ => $"{_.Runs.Text()} {Look(_)}"));

    // Each paragraph's text, look, weight and space after.
    static string Paragraphs(byte[] docx) =>
        string.Join(
            "; ",
            All(docx).Select(_ =>
            {
                var look = _.Runs[0].Properties;
                return $"{_.Runs.Text()} {Look(_)} {(look.Bold ? "bold " : "")}{(look.Italic ? "italic " : "")}{_.Properties.SpacingAfterPoints:0}";
            }));

    static string Look(ParagraphElement paragraph)
    {
        var look = paragraph.Runs[0].Properties;
        return $"{look.FontFamily} {look.FontSizePoints:0} {look.ColorHex}";
    }

    static string Labels(byte[] docx) =>
        string.Join("; ", All(docx).Select(_ => _.Properties.Numbering?.Text + _.Runs.Text()));

    static IEnumerable<ParagraphElement> All(byte[] docx) =>
        All(WrappedContent.Parse(docx).Elements);

    static IEnumerable<ParagraphElement> All(IEnumerable<DocumentElement> elements) =>
        elements.SelectMany(_ => _ switch
        {
            ParagraphElement paragraph => [paragraph],
            TableElement table => table.Rows.SelectMany(row => row.Cells).SelectMany(cell => All(cell.Content)),
            _ => []
        });
}
