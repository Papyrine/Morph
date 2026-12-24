using static TextBoxProbe;

/// <summary>
/// A text box in a line of text (<c>wp:inline</c>) stands there as a picture does, and its paragraphs are set in
/// it as in any box. It was one centred line in one look, on a line of its own. The numbers are what Word 16's
/// XPS (2026-12-24) has for the same documents: "BEFORE" over a line of "aa ", the drawing and " bb", over
/// "AFTER", all in Arial of 10pt on a Letter page with 1in margins. Word's own are 0.1pt right of the layout's
/// and half a point under them, as its pen rounds.
/// </summary>
public class InlineTextBoxTests
{
    const string ten = """<w:sz w:val="20"/>""";
    const string fits = "<wps:bodyPr><a:spAutoFit/></wps:bodyPr>";

    static readonly string cream = Solid("FFFFCC");
    static readonly string red = Solid("CC0000");
    static readonly string two = Ten("Hx one") + Ten("Hx two");
    static readonly (double, double, double, double) edges = (12, 18, 6, 9);

    public static IEnumerable<(string Name, string Drawing, int Mode, float X, float Y, float Width, float Height, float Base, float On)> Standing()
    {
        yield return ("plain", Inline(two, 200, 60, cream), 15, 85.9f, 83.5f, 200, 60, 143.5f, 285.88f);
        yield return ("tall", Inline(two, 200, 120, cream), 15, 85.9f, 83.5f, 200, 120, 203.5f, 285.88f);
        yield return ("an ellipse", Inline(two, 200, 60, cream, """<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>"""), 15, 85.9f, 83.5f, 200, 60, 143.5f, 285.88f);

        // the room the file says its effects take, which a document of Word 2007 has its shape twice in from
        yield return ("effects", Inline(two, 200, 60, cream, edges: edges), 15, 97.9f, 101.5f, 200, 60, 170.52f, 303.9f);
        yield return ("effects in mode 14", Inline(two, 200, 60, cream, edges: edges), 14, 97.9f, 101.5f, 200, 60, 170.52f, 303.9f);
        yield return ("effects in mode 12", Inline(two, 200, 60, cream, edges: edges), 12, 109.9f, 119.5f, 200, 60, 170.52f, 303.9f);
        yield return ("plain in mode 12", Inline(two, 200, 60, cream), 12, 85.9f, 83.5f, 200, 60, 143.5f, 285.88f);
        yield return ("raised", InLine(Shape(two, 200, 60, cream), 200, 60, properties: """<w:position w:val="24"/>"""), 15, 85.9f, 83.5f, 200, 60, 155.52f, 285.88f);

        // the size its text gives it, and not the one the file states
        yield return ("fits a longer text", Inline(two, 200, 20, cream, body: fits), 15, 85.9f, 83.5f, 200, 30.2f, 113.48f, 285.88f);
        yield return ("fits a shorter text", Inline(two, 200, 100, cream, body: fits), 15, 85.9f, 83.5f, 200, 30.2f, 113.48f, 285.88f);
        yield return ("does not wrap", Inline(two, 200, 60, cream, body: """<wps:bodyPr wrap="none"/>"""), 15, 85.9f, 83.5f, 46.1f, 60, 143.5f, 131.52f);
        yield return ("fits and does not wrap", Inline(two, 200, 60, cream, body: """<wps:bodyPr wrap="none"><a:spAutoFit/></wps:bodyPr>"""), 15, 85.9f, 83.5f, 46.1f, 30.2f, 113.48f, 131.52f);
        yield return ("fits nothing", Inline(Paragraph("", $"<w:rPr>{ten}</w:rPr>"), 200, 60, cream, body: fits), 15, 85.9f, 83.5f, 200, 18.7f, 102.07f, 285.88f);

        // a group, whose room is its members' where one of them fits its text
        yield return ("grouped", InLine(Group(Shape(two, 200, 60, cream) + Shape(null, 200, 10, red, y: 60), 200, 70), 200, 70), 15, 85.9f, 83.5f, 200, 60, 153.72f, 285.88f);
        yield return ("grouped, effects", InLine(Group(Shape(two, 100, 60, cream) + Shape(null, 100, 20, red, x: 100), 200, 60), 200, 60, edges), 15, 97.9f, 101.5f, 100, 60, 170.52f, 303.9f);
        yield return ("grouped, effects in mode 12", InLine(Group(Shape(two, 100, 60, cream) + Shape(null, 100, 20, red, x: 100), 200, 60), 200, 60, edges), 12, 109.9f, 119.5f, 100, 60, 170.52f, 303.9f);
        yield return ("grouped, fits its text", InLine(Group(Shape(two, 100, 60, cream, body: fits) + Shape(null, 100, 20, red, x: 100), 200, 60), 200, 60), 15, 85.9f, 83.5f, 100, 30.2f, 113.48f, 285.88f);
    }

    [Test]
    [MethodDataSource(nameof(Standing))]
    public async Task It_stands_in_its_line(string name, string drawing, int mode, float x, float y, float width, float height, float baseline, float on)
    {
        var page = Layout(Around(drawing), mode: mode)[0];
        var box = Shapes(page)[0];
        var line = page.Items.OfType<PlacedLine>().Single(_ => _.Images.Count > 0);

        await Assert.That(box.X).IsEqualTo(x).Within(0.2f).Because(name);
        await Assert.That(box.Y).IsEqualTo(y).Within(0.2f).Because(name);
        await Assert.That(box.Width).IsEqualTo(width).Within(0.2f).Because(name);
        await Assert.That(box.Height).IsEqualTo(height).Within(0.2f).Because(name);
        await Assert.That(line.Baseline).IsEqualTo(baseline).Within(0.6f).Because(name);
        await Assert.That(line.Runs[^1].X).IsEqualTo(on).Within(0.6f).Because(name);
        await Assert.That(Lines(page).Single(_ => _.Text == "AFTER").Baseline).IsEqualTo(baseline + 12).Within(0.8f).Because(name);
    }

    public static IEnumerable<(string Name, string Drawing, int Mode, float X, float Y, float Turn)> Texts()
    {
        yield return ("plain", Inline(two, 200, 60, cream), 15, 93.1f, 96.67f, 0);
        yield return ("in the middle", Inline(two, 200, 60, cream, body: """<wps:bodyPr anchor="ctr"/>"""), 15, 93.1f, 111.68f, 0);
        yield return ("at the bottom", Inline(two, 200, 60, cream, body: """<wps:bodyPr anchor="b"/>"""), 15, 93.1f, 126.7f, 0);
        yield return ("insets", Inline(two, 200, 90, cream, body: """<wps:bodyPr lIns="381000" tIns="254000" rIns="127000" bIns="63500"/>"""), 15, 115.92f, 113.48f, 0);
        yield return ("a line", Inline(two, 200, 60, cream + Line(6), edges: (3, 3, 3, 3)), 15, 99.1f, 102.68f, 0);

        // a document of Word 2007 leaves the text where a later one puts it, for all that its shape is further in
        yield return ("effects", Inline(two, 200, 60, cream + Line(6), edges: edges), 15, 108.1f, 117.7f, 0);
        yield return ("effects in mode 12", Inline(two, 200, 60, cream + Line(6), edges: edges), 12, 108.1f, 117.7f, 0);
        yield return ("grouped in mode 12", InLine(Group(Shape(two, 100, 60, cream) + Shape(null, 100, 20, red, x: 100), 200, 60), 200, 60, edges), 12, 105.1f, 114.7f, 0);

        yield return ("down its lines", Inline(two, 100, 90, cream, body: """<wps:bodyPr vert="eaVert"/>"""), 15, 169.38f, 87.07f, 90);
        yield return ("up its lines", Inline(two, 100, 90, cream, body: """<wps:bodyPr vert="vert270"/>"""), 15, 102.7f, 169.93f, -90);
        yield return ("turned", Inline(two, 200, 60, cream, turn: "rot=\"5400000\""), 15, 132.83f, 90.57f, 90);
        yield return ("upside down", Inline(two, 200, 60, cream, turn: "flipV=\"1\""), 15, 278.88f, 130.3f, -180);
        yield return ("turned with its group", InLine(Group(Shape(two, 100, 60, cream) + Shape(null, 100, 20, red, x: 100), 200, 60).Replace("<wpg:grpSpPr><a:xfrm>", "<wpg:grpSpPr><a:xfrm rot=\"5400000\">"), 200, 60), 15, 132.63f, 90.37f, 90);
    }

    [Test]
    [MethodDataSource(nameof(Texts))]
    public async Task Its_text_is_set_in_it(string name, string drawing, int mode, float x, float y, float turn)
    {
        var lines = Drawn(Layout(Around(drawing), mode: mode)[0]);
        var first = lines.Single(_ => _.Text == "Hx one");

        await Assert.That(first.X).IsEqualTo(x).Within(0.7f).Because(name);
        await Assert.That(first.Y).IsEqualTo(y).Within(0.9f).Because(name);
        await Assert.That(first.Turn).IsEqualTo(turn).Because(name);
        await Assert.That(lines.Select(_ => _.Text)).Contains("Hx two").Because(name);
    }

    [Test]
    public async Task Its_paragraphs_keep_their_own_looks()
    {
        var content = Paragraph(Run("Hx one", ten), """<w:jc w:val="center"/>""") +
                      Paragraph(Run("Hx two", ten), """<w:jc w:val="right"/>""") +
                      Paragraph(Run("Hx ", ten + """<w:color w:val="FF0000"/>""") + Run("three", ten + """<w:b/>"""), """<w:ind w:left="720"/>""");
        var page = Layout(Around(Inline(content, 200, 60, cream)))[0];
        var lines = Lines(page);

        // Word's own 169.97, 247.45 and 129.13, the page's stretch taken out (PageStretch)
        await Assert.That(lines.Single(_ => _.Text == "Hx one").X).IsEqualTo(169.8f).Within(0.05f);
        await Assert.That(lines.Single(_ => _.Text == "Hx two").X).IsEqualTo(247.2f).Within(0.05f);
        var third = lines.Single(_ => _.Text == "Hx three");
        await Assert.That(third.X).IsEqualTo(129).Within(0.05f);
        await Assert.That(third.Baseline).IsEqualTo(119.5f).Within(0.7f);
        await Assert.That(third.Color).IsEqualTo("FF0000");
    }

    [Test]
    public async Task A_table_in_it_is_a_table()
    {
        var page = Layout(Around(Inline(Table(two, 2000) + Ten("under"), 200, 80, cream)))[0];
        var boxed = page.Items.OfType<PlacedLine>().SelectMany(_ => _.BoxedItems).ToList();

        await Assert.That(boxed.OfType<PlacedTableRow>().Single().Cells.Single().Content.OfType<PlacedLine>().Count()).IsEqualTo(2);
        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["BEFORE", "aa  bb", "Hx one", "Hx two", "under", "AFTER"]);
    }

    [Test]
    public async Task Alone_it_goes_where_its_paragraph_does()
    {
        var page = Layout(Ten("BEFORE") + Paragraph(Inline(two, 200, 60, cream), """<w:jc w:val="center"/>""") + Ten("AFTER"), mode: 15)[0];

        await Assert.That(Shapes(page).Single().X).IsEqualTo(206).Within(0.2f);
        await Assert.That(Lines(page).Single(_ => _.Text == "AFTER").Baseline).IsEqualTo(153.13f).Within(0.6f);
    }

    [Test]
    [Arguments("""w:line="1800" w:lineRule="atLeast" """, 111.38f, 183.15f)]
    [Arguments("""w:line="480" w:lineRule="auto" """, 83.5f, 166.93f)]
    public async Task It_stands_on_the_baseline_of_a_spaced_line(string spacing, float top, float after)
    {
        var line = Paragraph(Run("aa ", ten) + Inline(two, 200, 60, cream) + Run(" bb", ten))
            .Replace("""w:line="240" w:lineRule="auto" """.TrimEnd(), spacing.TrimEnd());
        var boxed = Inline(two, 200, 60, cream);
        await Assert.That(line).Contains(boxed.Replace("""w:line="240" w:lineRule="auto" """.TrimEnd(), spacing.TrimEnd()));

        // the box's own lines stay single
        line = line.Replace(boxed.Replace("""w:line="240" w:lineRule="auto" """.TrimEnd(), spacing.TrimEnd()), boxed);
        var page = Layout(Ten("BEFORE") + line + Ten("AFTER"), mode: 15)[0];

        await Assert.That(Shapes(page).Single().Y).IsEqualTo(top).Within(0.6f);
        await Assert.That(Lines(page).Single(_ => _.Text == "AFTER").Baseline).IsEqualTo(after).Within(0.7f);
    }

    [Test]
    public async Task Lines_break_round_it()
    {
        int[] heights = [30, 60, 45, 20];
        var line = Run("aa ", ten) + string.Concat(heights.Select(_ => Inline(two, 150, _, cream) + Run($" b{_} ", ten)));
        var shapes = Shapes(Layout(Ten("BEFORE") + Paragraph(line) + Ten("AFTER"), mode: 15)[0]);
        (float X, float Y)[] expected = [(85.9f, 113.5f), (258.14f, 83.5f), (72, 145.62f), (244.24f, 170.62f)];

        await Assert.That(shapes.Count).IsEqualTo(4);
        for (var index = 0; index < shapes.Count; index++)
        {
            await Assert.That(shapes[index].X).IsEqualTo(expected[index].X).Within(0.4f);
            await Assert.That(shapes[index].Y).IsEqualTo(expected[index].Y).Within(0.4f);
        }
    }

    [Test]
    public async Task A_line_with_no_room_for_it_goes_to_the_next_page()
    {
        var pages = Layout(string.Concat(Enumerable.Range(0, 52).Select(_ => Ten($"line {_}"))) + Around(Inline(two, 200, 60, cream)), mode: 15);

        await Assert.That(pages.Count).IsEqualTo(2);
        await Assert.That(Shapes(pages[0])).IsEmpty();
        await Assert.That(Lines(pages[1]).Select(_ => _.Text)).Contains("Hx one");
        await Assert.That(Shapes(pages[1]).Single().Y).IsGreaterThanOrEqualTo(72);
    }

    [Test]
    public async Task A_box_in_a_line_of_its_text_stands_in_that_line()
    {
        var inner = Inline(Ten("deep"), 60, 30, red);
        var page = Layout(Around(Inline(Paragraph(Run("in ", ten) + inner + Run(" out", ten)), 200, 60, cream)), mode: 15)[0];
        var shapes = Shapes(page);

        // "in " is 10.56pt long and the outer box's insets 7.2 and 3.6
        await Assert.That(shapes[1].X - shapes[0].X).IsEqualTo(7.2f + 10.6f).Within(0.4f);
        await Assert.That(shapes[1].Y - shapes[0].Y).IsEqualTo(3.6f).Within(0.05f);
        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["BEFORE", "aa  bb", "in  out", "deep", "AFTER"]);
    }

    [Test]
    public async Task What_its_shapes_paint_over_is_what_comes_before_them()
    {
        // The box over the red shape, and the blue one over the box, text and all.
        var group = Group(Shape(null, 100, 60, red) + Shape(two, 200, 60, cream) + Shape(null, 50, 60, Solid("0000FF"), x: 150), 200, 60);
        var line = Layout(Around(InLine(group, 200, 60)))[0].Items.OfType<PlacedLine>().Single(_ => _.Images.Count > 0);
        var kinds = line.BoxedItems.Select(_ => _ switch
        {
            PlacedShape shape => shape.Shape.FillColorHex,
            PlacedImage {ShapeGroup: { } members} => string.Concat(members.Shapes.Select(shape => shape.FillColorHex)),
            _ => "text"
        });

        await Assert.That(string.Join(' ', kinds.Distinct())).IsEqualTo("CC0000 FFFFCC text 0000FF");
    }

    [Test]
    public async Task Warped_text_is_still_WordArt()
    {
        const string arched = """<wps:bodyPr><a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp></wps:bodyPr>""";
        var document = Parse(Paragraph(Inline(Ten("ARCH"), 200, 60, body: arched)));

        await Assert.That(document.Elements.OfType<WordArtElement>().Single().Text).IsEqualTo("ARCH");

        // and one that names no warp is not
        document = Parse(Paragraph(Inline(Ten("FLAT"), 200, 60, body: arched.Replace("textArchUp", "textNoShape"))));
        await Assert.That(document.Elements.OfType<WordArtElement>()).IsEmpty();
        await Assert.That(document.Elements.OfType<ParagraphElement>().Single().Runs.SelectMany(_ => _.TextBoxes).Count()).IsEqualTo(1);
    }

    [Test]
    public async Task Every_painter_draws_it()
    {
        // The box's corner, its bare end and the shape beside it, 72 points from the page's edges.
        var document = Parse(Paragraph(InLine(Group(Shape(Ten("HHHHHHHH"), 100, 60, cream) + Shape(null, 50, 60, red, x: 100), 150, 60), 150, 60)));

        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            await Assert.That((page.GetPixel(75, 75).Red, page.GetPixel(75, 75).Blue)).IsEqualTo(((byte) 255, (byte) 204)).Because(painter);
            await Assert.That((page.GetPixel(165, 125).Red, page.GetPixel(165, 125).Blue)).IsEqualTo(((byte) 255, (byte) 204)).Because(painter);
            await Assert.That((page.GetPixel(200, 100).Red, page.GetPixel(200, 100).Blue)).IsEqualTo(((byte) 204, (byte) 0)).Because(painter);

            var ink = Enumerable.Range(80, 50).SelectMany(across => Enumerable.Range(76, 12).Select(down => page.GetPixel(across, down).Red)).Min();
            await Assert.That((int) ink).IsLessThan(120).Because(painter);
        }

        var svg = ShapePainters.Svg(document);
        await Assert.That(svg).Contains("#ffffcc");
        await Assert.That(svg).Contains("#cc0000");
    }

    [Test]
    public async Task Html_keeps_it_in_its_line()
    {
        var html = HtmlExporter.Export(Parse(Around(Inline(two, 200, 60, cream, body: """<wps:bodyPr anchor="ctr"/>"""))), new());

        await Assert.That(html).Contains("""<svg style="width: 200pt; height: 60pt; overflow: visible" viewBox="0 0 266.67 80" """);
        await Assert.That(html).Contains("""<foreignObject x="0" y="0" width="266.67" height="80" overflow="visible"><div xmlns="http://www.w3.org/1999/xhtml" """);
        await Assert.That(html).Contains("justify-content: safe center");

        // between the two runs of its paragraph
        string[] parts = ["aa </span><svg", "Hx one", "Hx two", "</foreignObject></svg><span", " bb</span></p>"];
        await Assert.That(parts.Select(_ => html.IndexOf(_, StringComparison.Ordinal))).IsInOrder();
        await Assert.That(html).Contains(parts[0]);
    }

    [Test]
    public async Task Html_draws_a_group_in_the_order_it_is_painted()
    {
        var group = Group(Shape(null, 100, 60, red) + Shape(two, 200, 60, cream) + Shape(null, 50, 60, Solid("0000FF"), x: 150), 200, 60);
        var html = HtmlExporter.Export(Parse(Around(InLine(group, 200, 60))), new());
        int[] places = [At("#CC0000"), At("#FFFFCC"), At("Hx one"), At("#0000FF")];

        await Assert.That(places).IsInOrder();
        await Assert.That(places[0]).IsGreaterThan(0);

        int At(string text) =>
            html.IndexOf(text, StringComparison.OrdinalIgnoreCase);
    }

    [Test]
    public async Task Markdown_and_text_write_it_after_its_line()
    {
        var document = Parse(Around(Inline(two, 200, 60, cream)) + Paragraph(Inline(Ten("alone"), 200, 60, cream)));

        await Assert.That(MarkdownExporter.Export(document)).IsEqualTo("BEFORE\n\naa  bb\n\nHx one\n\nHx two\n\nAFTER\n\nalone\n");
        await Assert.That(TextExporter.Export(document, new())).IsEqualTo("BEFORE\n\naa bb\n\nHx one\n\nHx two\n\nAFTER\n\nalone\n");
    }

    [Test]
    public async Task Markdown_and_text_write_it_in_its_cell()
    {
        var document = Parse(Table(Paragraph(Run("cell") + Inline(two, 100, 40, cream))) + Table(Paragraph(Inline(two, 100, 40, cream))));

        var markdown = MarkdownExporter.Export(document);
        await Assert.That(markdown).Contains("| cell<br>Hx one<br>Hx two |");
        await Assert.That(markdown).Contains("| Hx one<br>Hx two |");
        await Assert.That(TextExporter.Export(document, new())).IsEqualTo("cell\nHx one\n\nHx two\n\nHx one\n\nHx two\n");
    }

    [Test]
    public async Task A_pages_text_has_it_after_its_line()
    {
        var document = Parse(Around(Inline(two, 200, 60, cream)) + NewPage + Paragraph(Inline(Ten("alone"), 200, 60, cream)) + Table(Paragraph(Run("cell") + Inline(two, 100, 40, cream))));
        var texts = PageTextReader.Read(document, Layout(document));

        await Assert.That(texts).IsEquivalentTo(["BEFORE\naa  bb\nHx one\nHx two\nAFTER", "alone\ncell Hx one Hx two"]);
    }

    [Test]
    public async Task A_header_has_it_too()
    {
        var page = Layout(Text("body"), Around(Inline(two, 200, 60, cream)))[0];

        await Assert.That(Lines(page).Select(_ => _.Text)).IsEquivalentTo(["BEFORE", "aa  bb", "Hx one", "Hx two", "AFTER", "body"]);
    }

    // As deep as a file can nest them (XmlNesting.Limit): each is sized by its text, which holds the next.
    [Test]
    [Timeout(30_000)]
    public async Task Boxes_in_boxes_take_no_longer_the_deeper_they_go(Cancel cancel)
    {
        var content = Ten("DEEP");
        for (var i = 0; i < 24; i++)
        {
            content = Paragraph(Inline(content, 400, 30, cream, body: fits));
        }

        var document = Parse(content);
        await Assert.That(Layout(document)[0].Items).IsNotEmpty();
        await Assert.That(TextExporter.Export(document, new())).IsEqualTo("DEEP\n");
        await Assert.That(HtmlExporter.Export(document, new())).Contains("DEEP");
        await Assert.That(cancel.IsCancellationRequested).IsFalse();
    }

    static string Ten(string text) =>
        Paragraph(Run(text, ten));

    static string Around(string drawing) =>
        Ten("BEFORE") + Paragraph(Run("aa ", ten) + drawing + Run(" bb", ten)) + Ten("AFTER");
}
