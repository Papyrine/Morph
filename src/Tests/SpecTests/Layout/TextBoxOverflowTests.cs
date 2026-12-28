using static TextBoxProbe;

/// <summary>
/// A text box of a fixed size shows only the text inside its text rectangle, and a line that crosses the edge is
/// cut through. The numbers are read from Word 16's XPS (2026-12-24), which draws each run of such a box under a
/// clip: from 187.3 to 216.2 down and 172.4 to 372.4 across for a box of 200 by 36pt at (172, 183.5) under a
/// 0.75pt line, with the insets Word gives a box.
/// </summary>
public class TextBoxOverflowTests
{
    const float left = 72;
    const float top = 72 + 36;

    static readonly string framed = Solid("FFFFCC") + Line(0.75);
    static readonly string five = string.Concat(Enumerable.Range(1, 5).Select(_ => Text($"Hxg {_}")));

    [Test]
    [Arguments("", 0.75, 60, 4.1f, 56f)]
    // the anchor does not matter, as text too deep for the box starts at its top
    [Arguments("""anchor="ctr" """, 0.75, 60, 4.1f, 56f)]
    [Arguments("""anchor="b" """, 0.75, 60, 4.1f, 56f)]
    // nor does what the body says of its overflow
    [Arguments("""vertOverflow="overflow" """, 0.75, 60, 4.1f, 56f)]
    [Arguments("""vertOverflow="clip" """, 0.75, 60, 4.1f, 56f)]
    // the insets and half the line are kept clear: 20pt and 12pt, and a line of 6pt
    [Arguments("""tIns="254000" bIns="152400" """, 0.75, 60, 20.4f, 47.6f)]
    [Arguments("""tIns="0" bIns="0" """, 0.75, 60, 0.4f, 59.6f)]
    [Arguments("", 6, 60, 6.6f, 53.4f)]
    public async Task It_is_cut_to_its_text_rectangle(string body, double line, double height, float from, float to)
    {
        var look = Solid("FFFFCC") + Line(line);
        var said = $"<wps:bodyPr {body}/>";
        foreach (var page in new[]
                 {
                     Layout(Paragraph(Box(five, 200, height, look, body: said))),
                     Layout(Paragraph(Box(five, 200, height, look, body: said)), mode: 12),
                     Layout(Paragraph(Float(Group(Shape(five, 200, height, look, body: said), 200, height), 200, height)))
                 })
        {
            var clip = Clips(page[0]).Single();
            await Assert.That(clip.X).IsEqualTo(left + (float) line / 2).Within(0.1f);
            await Assert.That(clip.Width).IsEqualTo(200 - (float) line).Within(0.1f);
            await Assert.That(clip.Y).IsEqualTo(top + from).Within(0.2f);
            await Assert.That(clip.Y + clip.Height).IsEqualTo(top + to).Within(0.2f);
        }

        // A box in a line of text, which stands at the top of the page
        var inline = Clips(Layout(Paragraph(Inline(five, 200, height, look, body: said)))[0]).Single();
        await Assert.That(inline.Y).IsEqualTo(72 + from).Within(0.7f);
        await Assert.That(inline.Height).IsEqualTo(to - from).Within(0.2f);
    }

    [Test]
    public async Task A_line_past_the_foot_goes_and_one_across_it_stays()
    {
        // Lines of 13.8pt in 28pt: two fit, the third begins 0.4pt above the foot
        var page = Layout(Paragraph(Box(five, 200, 36, framed)))[0];

        await Assert.That(string.Join('|', Lines(page).Select(_ => _.Text))).IsEqualTo("Hxg 1|Hxg 2|Hxg 3");
    }

    [Test]
    public async Task An_ellipse_is_cut_to_the_rectangle_inside_it()
    {
        // Word: 201.8 to 342.9 across and 195.8 to 231.2 down, of one of 200 by 60 at (172, 183.5)
        var page = Layout(Paragraph(Box(five, 200, 60, framed, geometry: """<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>""")))[0];

        var clip = Clips(page).Single();
        await Assert.That(clip.X).IsEqualTo(left + 29.7f).Within(0.3f);
        await Assert.That(clip.X + clip.Width).IsEqualTo(left + 170.3f).Within(0.3f);
        await Assert.That(clip.Y).IsEqualTo(top + 12.8f).Within(0.3f);
        await Assert.That(clip.Y + clip.Height).IsEqualTo(top + 47.2f).Within(0.3f);
    }

    [Test]
    // Lines down a box 200pt tall whose side insets are 20pt and 2pt show from 16pt above it to 1.6pt above
    // its foot, and lines up it from 2pt below its top to 16pt below its foot.
    // Across the lines the clip keeps to the insets, the first line at the box's right or at its left.
    [Arguments("vert", -16f, 198.4f, 2.4f)]
    [Arguments("vert270", 1.6f, 216f, 20.4f)]
    public async Task Lines_up_or_down_it_reach_past_their_ends_by_the_side_insets(string direction, float from, float to, float firstSide)
    {
        var body = $"""<wps:bodyPr vert="{direction}" lIns="254000" rIns="25400"/>""";
        var page = Layout(Paragraph(Box(five, 36, 200, framed, body: body)))[0];

        var group = page.Items.OfType<PlacedRotatedGroup>().Single();
        var clip = group.Items.OfType<PlacedClipGroup>().Single();
        // The group's box is laid out flat, about the box's own middle: its left is the box's top turned down
        // it, and its foot turned up it
        var start = clip.X - group.X;
        var end = start + clip.Width;
        var drawn = direction == "vert" ? (start, end) : (200 - end, 200 - start);
        await Assert.That(drawn.Item1).IsEqualTo(from).Within(0.5f);
        await Assert.That(drawn.Item2).IsEqualTo(to).Within(0.5f);
        await Assert.That(clip.Y - group.Y).IsEqualTo(firstSide).Within(0.1f);
        await Assert.That(clip.Height).IsEqualTo(36 - 22.75f).Within(0.1f);
    }

    [Test]
    public async Task Insets_that_leave_no_room_show_nothing()
    {
        var page = Layout(Paragraph(Box(five, 200, 36, framed, body: """<wps:bodyPr tIns="381000" bIns="381000"/>""")))[0];

        await Assert.That(Lines(page)).IsEmpty();
        await Assert.That(Shapes(page).Count).IsEqualTo(1);
    }

    [Test]
    public async Task Text_larger_than_its_exact_line_is_cut_at_the_top()
    {
        // 36pt letters on lines of 12pt, the first standing 9.6pt under the text's top
        var text = Paragraph(Run("Hxg", """<w:sz w:val="72"/>"""));
        text = text.Replace("""w:line="240" w:lineRule="auto" """.TrimEnd(), """w:line="240" w:lineRule="exact" """.TrimEnd());

        await Assert.That(Clips(Layout(Paragraph(Box(text, 200, 80, framed)))[0]).Count).IsEqualTo(1);
    }

    [Test]
    public async Task A_drawing_wider_than_it_is_cut_at_its_sides()
    {
        var page = Layout(Paragraph(Box(Paragraph(InlinePicture(300, 20)), 200, 60, framed)))[0];

        var clip = Clips(page).Single();
        await Assert.That(clip.X + clip.Width).IsEqualTo(left + 200 - 0.375f).Within(0.1f);
    }

    [Test]
    public async Task Text_it_has_room_for_is_left_as_it_is()
    {
        var two = Text("Hxg one") + Text("Hxg two");
        foreach (var body in new[]
                 {
                     "<wps:bodyPr/>",
                     """<wps:bodyPr anchor="b"/>""",
                     """<wps:bodyPr><a:spAutoFit/></wps:bodyPr>"""
                 })
        {
            var page = Layout(Paragraph(Box(two, 200, 36, framed, body: body)))[0];
            await Assert.That(Clips(page)).IsEmpty();
            await Assert.That(Lines(page).Count).IsEqualTo(2);
        }

        // and a box that fits its text has room for it all
        var fitted = Layout(Paragraph(Box(five, 200, 36, framed, body: """<wps:bodyPr><a:spAutoFit/></wps:bodyPr>""")))[0];
        await Assert.That(Clips(fitted)).IsEmpty();
        await Assert.That(Lines(fitted).Count).IsEqualTo(5);
    }

    [Test]
    [Arguments("ctr", "center")]
    [Arguments("b", "flex-end")]
    public async Task Html_starts_it_at_the_top_too(string anchor, string alignment)
    {
        var body = $"""<wps:bodyPr anchor="{anchor}"/>""";
        foreach (var box in new[] {Box(five, 200, 36, framed, body: body), Inline(five, 200, 36, framed, body: body)})
        {
            var html = HtmlExporter.Export(Parse(Paragraph(box)), new());
            await Assert.That(html).Contains("height: 36pt; overflow: hidden; clip-path: inset(3.98pt 0.38pt); box-sizing: border-box; padding: 3.98pt 7.58pt; ");
            await Assert.That(html).Contains($"justify-content: safe {alignment}");
        }

        // One that fits its text has none left over, and hides none
        var fitted = HtmlExporter.Export(Parse(Paragraph(Box(five, 200, 36, framed, body: $"""<wps:bodyPr anchor="{anchor}"><a:spAutoFit/></wps:bodyPr>"""))), new());
        await Assert.That(fitted).Contains($"justify-content: {alignment}");
    }

    [Test]
    public async Task Every_painter_cuts_it()
    {
        // Capitals 34pt high from about 9pt under the text's top, in 32pt of room: the box ends 40pt down.
        var text = Paragraph(Run("HHHH", """<w:sz w:val="96"/>"""));
        var document = Parse(Paragraph(Box(text, 200, 40, Solid("FFFFCC"))));
        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            await Assert.That(Darkest(128, 142)).IsLessThan(60).Because(painter);
            await Assert.That(Darkest(146, 160)).IsGreaterThan(190).Because(painter);

            int Darkest(int from, int to) =>
                Enumerable.Range(80, 100)
                    .SelectMany(across => Enumerable.Range(from, to - from).Select(down => (int) page.GetPixel(across, down).Red))
                    .Min();
        }
    }

    static List<PlacedClipGroup> Clips(LaidOutPage page) =>
        [.. Clips(page.Items)];

    static IEnumerable<PlacedClipGroup> Clips(IEnumerable<PlacedItem> items) =>
        items.SelectMany(item => item switch
        {
            PlacedClipGroup clip => [clip],
            PlacedLine line => Clips(line.BoxedItems),
            PlacedRotatedGroup group => Clips(group.Items),
            _ => Enumerable.Empty<PlacedClipGroup>()
        });
}
