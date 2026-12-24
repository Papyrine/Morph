using static TextBoxProbe;

/// <summary>
/// A floating text box holding one paragraph is a text box: it wraps its text, keeps each run's look, and
/// has its fill, its frame and its insets. It was read as a line of WordArt, which drew all of its text on
/// one line in its first run's look and nothing else. The numbers are Word's (probed 2026-12-24).
/// </summary>
public class OneParagraphTextBoxTests
{
    const string text = "one paragraph long enough to need more than the one line that its box is wide enough for";

    static readonly string cream = Solid("FFFFCC");

    [Test]
    public async Task Its_text_wraps_in_the_box()
    {
        var lines = BoxLines(Box(Text(text), look: cream));

        await Assert.That(lines.Count).IsEqualTo(3);
        await Assert.That(string.Concat(lines.Select(_ => _.Text.TrimEnd() + " ")).TrimEnd()).IsEqualTo(text);

        // Its insets, 7.2pt by 3.6pt, from the box's corner: 1in in, and 36pt under the anchor's top.
        await Assert.That(lines[0].X).IsEqualTo(79.2f).Within(0.1f);
        await Assert.That(lines[0].Baseline).IsBetween(72 + 36 + 3.6f + 10, 72 + 36 + 3.6f + 12);
    }

    [Test]
    public async Task It_keeps_its_fill_its_frame_and_each_runs_look()
    {
        var box = Parsed(Box(
            Paragraph(Run("plain ") + Run("bold red ", """<w:b/><w:color w:val="CC0000"/>""") + Run("large", """<w:sz w:val="40"/>""")),
            look: cream + Line(3)));

        await Assert.That(box.BackgroundColorHex).IsEqualTo("FFFFCC");
        await Assert.That(box.LineColorHex).IsEqualTo("0000FF");
        await Assert.That(box.LineWidthPoints).IsEqualTo(3);

        var runs = box.Content.Paragraph().Runs;
        await Assert.That(runs.Select(_ => _.Text)).IsEquivalentTo(["plain ", "bold red ", "large"]);
        await Assert.That(runs.Select(_ => _.Properties.Bold)).IsEquivalentTo([false, true, false]);
        await Assert.That(runs[1].Properties.ColorHex).IsEqualTo("CC0000");
        await Assert.That(runs[2].Properties.FontSizePoints).IsEqualTo(20);
    }

    [Test]
    public async Task Text_goes_round_it()
    {
        // The box is 60pt tall from 36pt below its anchor, and what follows starts under it.
        var body = Paragraph(Run("ANCHOR") + Box(Text("in the box"), look: cream, wrap: Top)) + Text("one") + Text("after");
        var lines = Lines(Layout(body)[0]);

        await Assert.That(lines.Single(_ => _.Text == "one").Baseline).IsLessThan(72 + 36);
        await Assert.That(lines.Single(_ => _.Text == "after").Baseline).IsGreaterThan(72 + 36 + 60);
    }

    [Test]
    [Arguments(0, 0f)]
    [Arguments(1, 0.5f)]
    [Arguments(6, 3f)]
    [Arguments(12, 6f)]
    public async Task Half_its_line_is_inside_it(int points, float inset)
    {
        var line = BoxLines(Box(Text("text"), look: cream + (points == 0 ? "" : Line(points))))[0];
        var bare = BoxLines(Box(Text("text"), look: cream))[0];

        // Across, the text starts on a whole pixel of Word's grid, 0.6pt
        await Assert.That(line.X - bare.X).IsEqualTo(inset).Within(0.11f);
        await Assert.That(line.Baseline - bare.Baseline).IsEqualTo(inset).Within(0.01f);
    }

    [Test]
    public async Task One_that_does_not_wrap_is_as_wide_as_its_line()
    {
        const string body = """<wps:bodyPr wrap="none"/>""";
        var lines = BoxLines(Box(Text(text), look: cream, body: body));
        await Assert.That(lines.Select(_ => _.Text)).IsEquivalentTo([text]);
        await Assert.That(lines[0].X).IsEqualTo(79.2f).Within(0.1f);

        // Its longest line is what the others are centred on.
        var centred = Paragraph(Run("short"), """<w:jc w:val="center"/>""");
        var two = BoxLines(Box(Text(text) + centred, look: cream, body: body));
        await Assert.That(two[1].X).IsGreaterThan(79.2f + 200);
    }

    // How far a 300x200pt box's text stood from where a rectangle's does, in Word.
    [Test]
    [Arguments("rect", 0, 0)]
    [Arguments("ellipse", 44.5, 29.4)]
    [Arguments("donut", 44.5, 29.4)]
    [Arguments("round2SameRect", 10.3, 10.2)]
    [Arguments("plaque", 24.1, 24)]
    [Arguments("octagon", 29.5, 29.4)]
    [Arguments("frame", 25.3, 25.2)]
    [Arguments("hexagon", 42.1, 28.2)]
    [Arguments("triangle", 75.1, 100.3)]
    [Arguments("rtTriangle", 25.3, 117.1)]
    [Arguments("homePlate", 0, 0)]
    [Arguments("chevron", 100.4, 0)]
    [Arguments("star5", 93.1, 76.8)]
    public async Task Its_text_stands_in_its_shapes_text_rectangle(string shape, double across, double down)
    {
        var geometry = $"""<a:prstGeom prst="{shape}"><a:avLst/></a:prstGeom>""";
        var line = BoxLines(Box(Text("text"), 300, 200, cream, geometry))[0];
        var plain = BoxLines(Box(Text("text"), 300, 200, cream))[0];

        await Assert.That(line.X - plain.X).IsEqualTo((float) across).Within(0.7f);
        await Assert.That(line.Baseline - plain.Baseline).IsEqualTo((float) down).Within(0.7f);
    }

    // The colour of text that names none, by what the shape names for it and what fills the box.
    [Test]
    [Arguments("", "", null)]
    [Arguments("", "3A3A3A", "FFFFFF")]
    [Arguments("", "3C3C3C", null)]
    [Arguments("FFFFFF", "", "FFFFFF")]
    [Arguments("FFFFFF", "FFFFCC", "FFFFFF")]
    [Arguments("00AA00", "", "00AA00")]
    [Arguments("000000", "000000", null)]
    public async Task Text_of_no_colour_takes_the_shapes_or_stands_out_on_its_fill(string font, string fill, string? expected)
    {
        var box = Box(
            Paragraph(Run("none ") + Run("auto ", """<w:color w:val="auto"/>""") + Run("red", """<w:color w:val="CC0000"/>""")) +
            Table(Text("cell"), 2000) +
            Paragraph(""),
            look: fill.Length == 0 ? "" : Solid(fill),
            style: font.Length == 0 ? "" : Style($"""<a:srgbClr val="{font}"/>"""));
        var content = Parsed(box).Content;
        var runs = content.OfType<ParagraphElement>().First().Runs;
        var cell = content.OfType<TableElement>().Single().Rows[0].Cells[0].Content.Paragraph().Runs;

        await Assert.That(runs[0].Properties.ColorHex).IsEqualTo(expected);
        await Assert.That(runs[1].Properties.ColorHex).IsEqualTo(expected);
        await Assert.That(runs[2].Properties.ColorHex).IsEqualTo("CC0000");
        await Assert.That(cell[0].Properties.ColorHex).IsEqualTo(expected);
    }

    [Test]
    public async Task The_text_round_a_dark_box_keeps_its_colour()
    {
        // The box's white text and the body's black are resolved from the same style.
        var elements = Parse(Text("before") + Paragraph(Run("ANCHOR") + Box(Text("inside"), look: Solid("000000"))) + Text("after")).Elements;
        var outside = elements.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Where(_ => _.Text is "before" or "ANCHOR" or "after").ToList();

        await Assert.That(outside.Count).IsEqualTo(3);
        await Assert.That(outside.All(_ => _.Properties.ColorHex == null)).IsTrue();
        await Assert.That(elements.OfType<FloatingTextBoxElement>().Single().Content.Paragraph().Runs[0].Properties.ColorHex).IsEqualTo("FFFFFF");
    }

    [Test]
    public async Task Html_keeps_the_line_of_one_that_does_not_wrap()
    {
        var html = Html(Box(Text(text), body: """<wps:bodyPr wrap="none"/>"""));
        await Assert.That(html).Contains("width: max-content; white-space: nowrap; height: 60pt");

        await Assert.That(Html(Box(Text(text)))).DoesNotContain("nowrap");
    }

    static string Html(string box)
    {
        var document = Parse(Paragraph(Run("ANCHOR") + box));
        return HtmlExporter.Export(
            document,
            new()
            {
                EmitDocument = false
            });
    }

    static FloatingTextBoxElement Parsed(string box) =>
        Parse(Paragraph(Run("ANCHOR") + box)).Elements.OfType<FloatingTextBoxElement>().Single();

    static List<(string Text, float X, float Baseline, string? Color)> BoxLines(string box) =>
        [.. Lines(Layout(Paragraph(Run("ANCHOR") + box))[0]).Where(_ => _.Text != "ANCHOR")];
}
