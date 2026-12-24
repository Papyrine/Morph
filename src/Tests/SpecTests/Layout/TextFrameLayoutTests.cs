/// <summary>
/// Text frames (<c>w:framePr</c>): which paragraphs stand in one, where it stands, how large it is, and what
/// it does to the text beside it and to the page. Every number was read off Word's XPS of a document that
/// varies only it, and which paragraphs are frames over COM (Word 16, 2026-12-25; <see cref="WrapProbe"/>).
/// Morph lifted only a block at a page's foot until then, and in a header or footer no frame at all.
/// </summary>
public class TextFrameLayoutTests
{
    // 100pt wide, 150pt into the margins, under the paragraph before it. The offset of a twip is Word's own
    // spelling of none (w:y="0" would say inline).
    const string beside = """w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="3000" w:y="1" """;

    static string Shaded(string color = "FFFF00") =>
        $"""<w:shd w:val="clear" w:color="auto" w:fill="{color}"/>""";

    static LaidOutPage Page(string content, string after = "") =>
        WrapProbe.Layout(WrapProbe.Paragraph("before") + content + (after.Length > 0 ? after : WrapProbe.Paragraph(WrapProbe.Words) + WrapProbe.Paragraph("tail")))[0];

    static int Frames(string body, string styles = "") =>
        new DocumentParser()
            .Parse(new MemoryStream(WrapProbe.Build(body, styles: styles)))
            .Elements
            .OfType<PositionedFrameElement>()
            .Count();

    [Test]
    // Word's own neutral frame, which it writes on a paragraph taken out of the frame its style puts it in
    [Arguments("""w:wrap="auto" w:hAnchor="text" w:vAnchor="margin" w:xAlign="left" w:yAlign="inline" """, 0)]
    [Arguments("""w:wrap="auto" w:hAnchor="text" w:vAnchor="margin" w:hSpace="200" """, 0)]
    [Arguments("""w:vAnchor="page" """, 0)]
    [Arguments("""w:hSpace="200" w:vSpace="200" """, 0)]
    [Arguments("""w:hRule="exact" """, 0)]
    [Arguments("""w:w="0" w:x="0" w:y="0" """, 0)]
    [Arguments("""w:anchorLock="1" """, 0)]
    [Arguments("""w:w="2000" """, 1)]
    [Arguments("""w:h="500" """, 1)]
    [Arguments("""w:hAnchor="margin" """, 1)]
    [Arguments("""w:hAnchor="page" """, 1)]
    [Arguments("""w:vAnchor="text" """, 1)]
    [Arguments("""w:wrap="around" """, 1)]
    [Arguments("""w:wrap="none" """, 1)]
    [Arguments("""w:wrap="notBeside" """, 1)]
    [Arguments("""w:x="1" """, 1)]
    [Arguments("""w:xAlign="right" """, 1)]
    [Arguments("""w:y="1" """, 1)]
    [Arguments("""w:yAlign="top" """, 1)]
    // A drop cap is a frame of another kind, and one that anchors nothing is text (feature_capture/01)
    [Arguments("""w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text" """, 0)]
    [Arguments("""w:dropCap="drop" w:lines="3" """, 0)]
    public async Task What_makes_a_frame(string attributes, int count) =>
        await Assert.That(Frames(WrapProbe.Framed("FRAME", attributes) + WrapProbe.Paragraph("after"))).IsEqualTo(count);

    [Test]
    public async Task Paragraphs_one_after_another_in_the_same_frame_share_it()
    {
        var alike = WrapProbe.Framed("first", beside) + WrapProbe.Framed("second", beside);

        await Assert.That(Frames(alike)).IsEqualTo(1);
        await Assert.That(Frames(WrapProbe.Framed("first", beside) + WrapProbe.Framed("second", beside + """w:hSpace="20" """))).IsEqualTo(2);
        await Assert.That(Frames(WrapProbe.Framed("first", beside) + WrapProbe.Paragraph("between") + WrapProbe.Framed("second", beside))).IsEqualTo(2);

        var page = Page(alike);
        await Assert.That(WrapProbe.LineOf(page, "second").Y - WrapProbe.LineOf(page, "first").Y).IsEqualTo(WrapProbe.Line).Within(0.05f);
    }

    [Test]
    public async Task An_empty_paragraph_keeps_its_line_in_a_frame()
    {
        var page = Page(WrapProbe.Framed("first", beside) + WrapProbe.Framed("", beside) + WrapProbe.Framed("third", beside));

        await Assert.That(WrapProbe.LineOf(page, "third").Y - WrapProbe.LineOf(page, "first").Y).IsEqualTo(2 * WrapProbe.Line).Within(0.05f);
    }

    const string styles =
        $"""
         <w:style w:type="paragraph" w:styleId="A"><w:name w:val="A"/><w:pPr><w:framePr {beside}/></w:pPr></w:style>
         <w:style w:type="paragraph" w:styleId="B"><w:name w:val="B"/><w:basedOn w:val="A"/><w:pPr><w:framePr w:xAlign="right"/></w:pPr></w:style>
         """;

    [Test]
    [Arguments("A", "", 222f)]
    // a style based on another, and a paragraph, change what they name and keep the rest: 100pt wide at the
    // right margin
    [Arguments("B", "", 440f)]
    [Arguments("A", """<w:framePr w:x="5000"/>""", 322f)]
    [Arguments("A", """<w:framePr w:xAlign="right"/>""", 440f)]
    // with no width, as wide as its 35pt of text
    [Arguments("B", """<w:framePr w:w="0"/>""", 505f)]
    public async Task A_frame_is_its_paragraphs_over_its_styles(string style, string direct, float left)
    {
        var page = WrapProbe.Layout(WrapProbe.Paragraph("before") + WrapProbe.Paragraph("FRAME", $"""<w:pStyle w:val="{style}"/>{direct}""") + WrapProbe.Paragraph("after"), styles: styles)[0];

        await Assert.That(WrapProbe.LineOf(page, "FRAME").X).IsEqualTo(left).Within(0.1f);
    }

    [Test]
    // Over each anchor of the page 100pt wide, or 35pt, with 1in margins
    [Arguments("""w:w="2000" w:hAnchor="text" """, 72f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:x="4000" """, 272f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:x="-600" """, 42f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:xAlign="center" """, 256f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:xAlign="right" """, 440f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:xAlign="inside" """, 72f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:xAlign="outside" """, 440f)]
    [Arguments("""w:w="2000" w:hAnchor="page" w:x="4000" """, 200f)]
    [Arguments("""w:w="2000" w:hAnchor="page" w:xAlign="center" """, 256f)]
    // the page's left ends at the margin and its right starts there, no further than the paper
    [Arguments("""w:w="1000" w:hAnchor="page" w:xAlign="left" """, 22f)]
    [Arguments("""w:w="1000" w:hSpace="200" w:hAnchor="page" w:xAlign="left" """, 12f)]
    [Arguments("""w:w="4000" w:hAnchor="page" w:xAlign="left" """, 0f)]
    [Arguments("""w:w="1000" w:hAnchor="page" w:xAlign="right" """, 540f)]
    [Arguments("""w:w="1000" w:hSpace="200" w:hAnchor="page" w:xAlign="right" """, 550f)]
    [Arguments("""w:w="4000" w:hAnchor="page" w:xAlign="right" """, 412f)]
    [Arguments("""w:hAnchor="margin" w:xAlign="right" """, 505f)]
    // an offset wins over an alignment, one of nothing too
    [Arguments("""w:w="2000" w:hAnchor="margin" w:xAlign="right" w:x="4000" """, 272f)]
    [Arguments("""w:w="2000" w:hAnchor="margin" w:xAlign="right" w:x="0" """, 72f)]
    public async Task Across_it_stands_where_its_anchor_puts_it(string attributes, float left)
    {
        var page = Page(WrapProbe.Framed("FRAME", """w:wrap="around" w:vAnchor="text" w:y="1" """ + attributes));

        await Assert.That(WrapProbe.LineOf(page, "FRAME").X).IsEqualTo(left).Within(0.1f);
    }

    [Test]
    [Arguments("""w:vAnchor="text" w:y="600" """, 113.5f)]
    [Arguments("""w:vAnchor="text" w:yAlign="bottom" """, 83.5f)]
    [Arguments("""w:vAnchor="margin" w:y="600" """, 102f)]
    [Arguments("""w:vAnchor="margin" w:y="-600" """, 42f)]
    [Arguments("""w:vAnchor="margin" w:yAlign="top" """, 72f)]
    [Arguments("""w:vAnchor="margin" w:yAlign="inside" """, 72f)]
    [Arguments("""w:vAnchor="margin" w:yAlign="center" """, 390.25f)]
    [Arguments("""w:vAnchor="margin" w:yAlign="bottom" """, 708.5f)]
    [Arguments("""w:vAnchor="margin" w:yAlign="outside" """, 708.5f)]
    [Arguments("""w:vAnchor="page" w:y="600" """, 30f)]
    [Arguments("""w:vAnchor="page" w:yAlign="top" """, 0f)]
    [Arguments("""w:vAnchor="page" w:yAlign="center" """, 390.25f)]
    [Arguments("""w:vAnchor="page" w:yAlign="bottom" """, 780.5f)]
    // half the header's and the footer's distance from the paper's edges, 36pt here
    [Arguments("""w:vAnchor="page" w:yAlign="inside" """, 18f)]
    [Arguments("""w:vAnchor="page" w:yAlign="outside" """, 762.5f)]
    // no part of it leaves the paper
    [Arguments("""w:vAnchor="page" w:y="-600" """, 0f)]
    [Arguments("""w:vAnchor="page" w:y="20000" """, 780.5f)]
    public async Task Down_it_stands_where_its_anchor_puts_it(string attributes, float top)
    {
        var page = Page(WrapProbe.Framed("FRAME", """w:w="2000" w:wrap="around" w:hAnchor="margin" w:x="3000" """ + attributes));

        await Assert.That(WrapProbe.LineOf(page, "FRAME").Y).IsEqualTo(top).Within(0.1f);
    }

    [Test]
    public async Task The_inside_of_an_even_page_is_its_right()
    {
        var page = WrapProbe.Layout(
            WrapProbe.Paragraph("one") +
            WrapProbe.Paragraph("two", "<w:pageBreakBefore/>") +
            WrapProbe.Framed("inside", """w:w="2000" w:wrap="none" w:vAnchor="text" w:hAnchor="margin" w:xAlign="inside" w:y="1" """) +
            WrapProbe.Framed("outside", """w:w="2000" w:wrap="none" w:vAnchor="text" w:hAnchor="margin" w:xAlign="outside" w:y="1" """) +
            WrapProbe.Paragraph("after"))[1];

        await Assert.That(WrapProbe.LineOf(page, "inside").X).IsEqualTo(440).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(page, "outside").X).IsEqualTo(72).Within(0.1f);
    }

    [Test]
    public async Task It_hangs_from_under_the_space_kept_above_the_next_paragraph()
    {
        // 30pt after the paragraph before it is above the frame, and the next one's 40pt before is not
        var page = WrapProbe.Layout(
            WrapProbe.Paragraph("before", """<w:spacing w:after="600"/>""") +
            WrapProbe.Framed("FRAME", beside) +
            WrapProbe.Paragraph("after", """<w:spacing w:before="800"/>"""))[0];

        await Assert.That(WrapProbe.LineOf(page, "FRAME").Y).IsEqualTo(113.55f).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(page, "after").Y).IsEqualTo(123.5f).Within(0.1f);
    }

    [Test]
    public async Task Without_a_width_it_is_as_wide_as_one_line_and_as_the_column_with_more()
    {
        const string anywhere = """w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="3000" w:y="1" """;

        // its text and its indents, 35pt and 20pt; two paragraphs, and one of two lines, are 468pt
        await Assert.That(Shade(WrapProbe.Framed("FRAME", anywhere, Shaded())).Width).IsEqualTo(35f).Within(0.1f);
        await Assert.That(Shade(WrapProbe.Framed("FRAME", anywhere, """<w:shd w:val="clear" w:fill="FFFF00"/><w:ind w:left="400"/>""")).Width).IsEqualTo(35f).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(Page(WrapProbe.Framed("FRAME", anywhere, """<w:ind w:left="400"/>""")), "FRAME").X).IsEqualTo(242).Within(0.1f);
        await Assert.That(Shade(WrapProbe.Framed("one", anywhere, Shaded()) + WrapProbe.Framed("two", anywhere, Shaded())).Width).IsEqualTo(468);
        await Assert.That(Shade(WrapProbe.Framed(WrapProbe.Words, anywhere, Shaded())).Width).IsEqualTo(468);
    }

    static PlacedShading Shade(string content, string color = "FFFF00") =>
        Page(content).Items.OfType<PlacedShading>().First(_ => _.ColorHex == color);

    [Test]
    // Two lines are 23pt: the second paragraph's shading reaches down to a taller frame's foot
    [Arguments("", 11.5f)]
    [Arguments("""w:h="1200" """, 48.5f)]
    [Arguments("""w:h="1200" w:hRule="atLeast" """, 48.5f)]
    [Arguments("""w:h="1200" w:hRule="exact" """, 48.5f)]
    [Arguments("""w:h="1200" w:hRule="auto" """, 11.5f)]
    [Arguments("""w:h="300" """, 11.5f)]
    // and stops at a shorter one's, whose text goes on past it
    [Arguments("""w:h="300" w:hRule="exact" """, 3.5f)]
    public async Task The_height_is_the_least_or_the_whole(string height, float shaded)
    {
        var frame = WrapProbe.Framed("one", beside + height, Shaded()) + WrapProbe.Framed("two", beside + height, Shaded("00FF00"));

        await Assert.That(Shade(frame).Height).IsEqualTo(11.5f).Within(0.05f);
        await Assert.That(Shade(frame, "00FF00").Height).IsEqualTo(shaded).Within(0.05f);
        await Assert.That(WrapProbe.LineOf(Page(frame), "two").Y).IsEqualTo(95.05f).Within(0.05f);
    }

    [Test]
    public async Task A_border_ends_at_the_foot_of_a_frame_with_a_height()
    {
        const string box = """<w:pBdr><w:top w:val="single" w:sz="48" w:space="10" w:color="FF0000"/><w:left w:val="single" w:sz="48" w:space="10" w:color="FF0000"/><w:bottom w:val="single" w:sz="48" w:space="10" w:color="FF0000"/><w:right w:val="single" w:sz="48" w:space="10" w:color="FF0000"/></w:pBdr>""";
        var page = Page(WrapProbe.Framed("FRAME", beside + """w:h="1200" w:hRule="exact" """, box));

        // 6pt rules in a frame from 83.55 to 143.55: Word's text is at 109.27, under the rule and its 10pt
        var border = page.Items.OfType<PlacedBorder>().Single(_ => _.Height > 0);
        await Assert.That(border.Y + border.Height + 6).IsEqualTo(143.55f).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(page, "FRAME").Y).IsEqualTo(99.55f).Within(0.1f);
    }

    [Test]
    [Arguments(53, 0)]
    [Arguments(54, 1)]
    public async Task One_that_does_not_fit_takes_the_text_after_it_to_the_next_page(int lines, int page)
    {
        // 56 lines to a page, the last ending at 716; a frame of three
        var frame = WrapProbe.Framed("one", beside) + WrapProbe.Framed("two", beside) + WrapProbe.Framed("three", beside);
        var pages = WrapProbe.Layout(WrapProbe.Lines(lines) + frame + WrapProbe.Paragraph("after"));

        await Assert.That(WrapProbe.TextLines(pages[page]).Select(WrapProbe.TextOf)).Contains("three");
        await Assert.That(WrapProbe.TextLines(pages[page]).Select(WrapProbe.TextOf)).Contains("after");
        await Assert.That(pages.Count).IsEqualTo(page + 1);
    }

    [Test]
    public async Task One_that_fits_stays_whatever_its_offset_and_whatever_follows()
    {
        // One line 30pt under the last but one line of the page reaches past the bottom margin
        var low = WrapProbe.Layout(WrapProbe.Lines(54) + WrapProbe.Framed("FRAME", """w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="3000" w:y="600" """) + WrapProbe.Paragraph("after"));
        await Assert.That(low.Count).IsEqualTo(1);
        await Assert.That(WrapProbe.LineOf(low[0], "FRAME").Y).IsEqualTo(72 + 54 * WrapProbe.Line + 30).Within(0.1f);

        var ahead = WrapProbe.Layout(WrapProbe.Lines(5) + WrapProbe.Framed("FRAME", beside) + WrapProbe.Paragraph("after", "<w:pageBreakBefore/>"));
        await Assert.That(WrapProbe.LineOf(ahead[0], "FRAME").Y).IsEqualTo(129.55f).Within(0.1f);
    }

    [Test]
    public async Task One_anchored_to_the_margin_stays_on_a_full_page()
    {
        var pages = WrapProbe.Layout(WrapProbe.Lines(56) + WrapProbe.Framed("FRAME", """w:w="2000" w:wrap="around" w:vAnchor="margin" w:hAnchor="margin" w:x="3000" w:y="2000" """) + WrapProbe.Paragraph("after"));

        await Assert.That(WrapProbe.LineOf(pages[0], "FRAME").Y).IsEqualTo(172).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(pages[1], "after").Y).IsEqualTo(72).Within(0.1f);
    }

    [Test]
    [Arguments("around", "text", 72f)]
    [Arguments("around", "margin", 72f)]
    [Arguments("none", "text", 72f)]
    // the text goes under the frame and keeps its spacing there
    [Arguments("notBeside", "text", 112f)]
    public async Task A_frame_first_in_the_document_drops_the_first_paragraphs_space_before(string wrap, string anchor, float top)
    {
        var page = WrapProbe.Layout(
            WrapProbe.Framed("FRAME", $"""w:w="2000" w:wrap="{wrap}" w:vAnchor="{anchor}" w:hAnchor="margin" w:x="6000" w:y="1" """) +
            WrapProbe.Paragraph("after", """<w:spacing w:before="800"/>"""))[0];

        await Assert.That(WrapProbe.LineOf(page, "after").Y).IsGreaterThanOrEqualTo(top - 0.01f);
        await Assert.That(WrapProbe.LineOf(page, "after").Y).IsLessThan(top + 12);
    }

    [Test]
    [Arguments("around", 322f, 83.5f)]
    [Arguments("tight", 322f, 83.5f)]
    [Arguments("through", 322f, 83.5f)]
    [Arguments("auto", 322f, 83.5f)]
    [Arguments("none", 72f, 83.5f)]
    [Arguments("notBeside", 72f, 95.05f)]
    public async Task The_text_goes_round_it(string wrap, float left, float top)
    {
        // At the left margin, 250pt wide
        var page = Page(WrapProbe.Framed("FRAME", $"""w:w="5000" w:wrap="{wrap}" w:vAnchor="text" w:hAnchor="margin" w:y="1" """));
        var line = WrapProbe.LineOf(page, "word01");

        await Assert.That(line.X).IsEqualTo(left).Within(0.1f);
        await Assert.That(line.Y).IsEqualTo(top).Within(0.1f);
    }

    [Test]
    public async Task Its_distances_and_its_borders_keep_the_text_away()
    {
        const string box = """<w:pBdr><w:left w:val="single" w:sz="48" w:space="10" w:color="FF0000"/><w:right w:val="single" w:sz="48" w:space="10" w:color="FF0000"/></w:pBdr>""";
        const string wide = """w:w="5000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:y="1" """;

        await Assert.That(WrapProbe.LineOf(Page(WrapProbe.Framed("FRAME", wide + """w:hSpace="200" """)), "word01").X).IsEqualTo(332).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(Page(WrapProbe.Framed("FRAME", wide, box)), "word01").X).IsEqualTo(338).Within(0.1f);
    }

    [Test]
    // The room right of a frame at the left margin, in twips: text in more than 18pt of it from
    // compatibility mode 15 on, and in more than 72pt before
    [Arguments(15, 360, false)]
    [Arguments(15, 361, true)]
    [Arguments(14, 1440, false)]
    [Arguments(14, 1450, true)]
    [Arguments(11, 1440, false)]
    [Arguments(11, 1450, true)]
    public async Task The_least_room_text_is_set_in_beside_it(int mode, int room, bool isBeside)
    {
        var page = WrapProbe.Layout(
            WrapProbe.Paragraph("before") +
            WrapProbe.Framed("FRAME", $"""w:w="{9360 - room}" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:y="1" """) +
            WrapProbe.Paragraph("a b c d e f"),
            mode)[0];

        await Assert.That(WrapProbe.LineOf(page, "a").X > 400).IsEqualTo(isBeside);
    }

    // Word's page number in a footer: Insert, Page Number, or the old Format, Page Numbers command
    const string number = """w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1" """;
    const string field = """<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>""";

    [Test]
    public async Task A_page_number_frame_stands_at_the_end_of_the_footers_line()
    {
        var pages = WrapProbe.Layout(WrapProbe.Lines(57), footer: WrapProbe.Framed(field, number) + WrapProbe.Paragraph("footer text"));

        for (var index = 0; index < 2; index++)
        {
            var text = WrapProbe.LineOf(pages[index], "footer text");
            var page = WrapProbe.LineOf(pages[index], (index + 1).ToString(CultureInfo.InvariantCulture));
            await Assert.That(text.X).IsEqualTo(72);
            await Assert.That(page.X).IsEqualTo(534.45f).Within(0.1f);
            await Assert.That(text.Y).IsEqualTo(744.5f).Within(0.1f);
            await Assert.That(page.Y).IsEqualTo(744.55f).Within(0.1f);
        }

        // A one-line footer leaves the page all its lines
        await Assert.That(WrapProbe.TextLines(pages[0]).Count(_ => WrapProbe.TextOf(_).StartsWith("line", StringComparison.Ordinal))).IsEqualTo(56);
    }

    static string Tall(string wrap = "around") =>
        string.Concat(new[] {"one", "two", "three", "four", "five"}.Select(_ => WrapProbe.Framed(_, beside.Replace("around", wrap))));

    [Test]
    public async Task A_headers_frame_leaves_the_body_where_it_is_and_the_body_goes_round_it()
    {
        var page = WrapProbe.Layout(WrapProbe.Paragraph(WrapProbe.Words), header: Tall() + WrapProbe.Paragraph("header text"))[0];

        // The frame is 57.5pt tall from 36.05, its foot at 93.55, across the body's first two lines
        await Assert.That(WrapProbe.LineOf(page, "five").Y).IsEqualTo(82.05f).Within(0.1f);
        var first = WrapProbe.LineOf(page, "word01");
        await Assert.That(first.Y).IsEqualTo(72).Within(0.1f);
        await Assert.That(first.X + first.Width <= 222.1f || first.X >= 321.9f).IsTrue();

        var over = WrapProbe.Layout(WrapProbe.Paragraph(WrapProbe.Words), header: Tall("none") + WrapProbe.Paragraph("header text"))[0];
        await Assert.That(WrapProbe.LineOf(over, "word01").Width).IsGreaterThan(420);
    }

    [Test]
    public async Task A_footers_frame_is_kept_on_the_paper()
    {
        var page = WrapProbe.Layout(WrapProbe.Lines(3), footer: Tall() + WrapProbe.Paragraph("footer text"))[0];

        // From the footer's line at 744.5 it would end at 802: it ends at 792
        await Assert.That(WrapProbe.LineOf(page, "five").Y).IsEqualTo(780.5f).Within(0.1f);
    }

    [Test]
    public async Task A_footers_frame_anchored_to_the_margin_stands_in_the_body()
    {
        const string margin = """w:w="2000" w:wrap="around" w:hAnchor="margin" w:vAnchor="margin" w:x="3000" """;

        var top = WrapProbe.Layout(WrapProbe.Lines(3), footer: WrapProbe.Framed("FRAME", margin + """w:y="700" """) + WrapProbe.Paragraph("footer text"))[0];
        await Assert.That(WrapProbe.LineOf(top, "FRAME").Y).IsEqualTo(107).Within(0.1f);

        var bottom = WrapProbe.Layout(WrapProbe.Lines(3), footer: WrapProbe.Framed("FRAME", margin + """w:yAlign="bottom" """) + WrapProbe.Paragraph("footer text"))[0];
        await Assert.That(WrapProbe.LineOf(bottom, "FRAME").Y).IsEqualTo(708.5f).Within(0.1f);
    }

    [Test]
    public async Task A_note_or_a_text_box_has_no_frames()
    {
        var note = $"""<w:footnote w:id="1">{WrapProbe.Paragraph("note one")}{WrapProbe.Framed("note two", beside)}{WrapProbe.Paragraph("note three")}</w:footnote>""";
        var page = WrapProbe.Layout(WrapProbe.Paragraph("""<w:r><w:t>text</w:t><w:footnoteReference w:id="1"/></w:r>"""), footnotes: note)[0];

        await Assert.That(WrapProbe.LineOf(page, "note two").X).IsEqualTo(72).Within(0.1f);
        await Assert.That(WrapProbe.LineOf(page, "note three").Y - WrapProbe.LineOf(page, "note one").Y).IsEqualTo(2 * WrapProbe.Line).Within(0.1f);
    }

    [Test]
    public async Task A_note_cited_in_a_frame_is_at_the_foot_of_its_page()
    {
        var note = $"""<w:footnote w:id="1">{WrapProbe.Paragraph("the note")}</w:footnote>""";
        var pages = WrapProbe.Layout(
            WrapProbe.Lines(3) + WrapProbe.Framed("""<w:r><w:t>framed</w:t><w:footnoteReference w:id="1"/></w:r>""", beside) + WrapProbe.Paragraph("after"),
            footnotes: note);

        await Assert.That(WrapProbe.LineOf(pages[0], "the note").Y).IsGreaterThan(600);
    }

    [Test]
    [Arguments("""w:w="1" w:h="1" w:hRule="exact" w:x="999999999" w:y="999999999" """)]
    [Arguments("""w:w="999999999" w:h="999999999" w:x="-999999999" w:y="-999999999" """)]
    [Arguments("""w:hSpace="999999999" w:vSpace="999999999" w:w="100" """)]
    [Arguments("""w:hSpace="-200" w:vSpace="-200" w:w="-100" w:h="-100" w:x="nothing" """)]
    public async Task What_no_page_holds_is_cut_to_one(string attributes)
    {
        var pages = WrapProbe.Layout(
            WrapProbe.Paragraph("before") + WrapProbe.Framed("FRAME", attributes + """w:wrap="around" w:vAnchor="text" """) + WrapProbe.Paragraph(WrapProbe.Words),
            header: WrapProbe.Framed("FRAME", attributes + """w:wrap="around" w:vAnchor="text" """) + WrapProbe.Paragraph("header"));

        await Assert.That(pages.Count).IsLessThan(12);
        await Assert.That(string.Concat(pages.SelectMany(WrapProbe.TextLines).Select(WrapProbe.TextOf))).Contains("word99");
    }
}
