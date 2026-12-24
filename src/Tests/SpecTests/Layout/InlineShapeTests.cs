using static TextBoxProbe;

/// <summary>
/// A shape without text in a line of text (<c>wp:inline</c>), alone and in a group, is drawn as a floating one is:
/// with gradients, patterns and pictures cut to it, with what its style gives, flipped and turned. A lone one took
/// a colour or a whole picture, and one with anything else was left out of its line. The numbers are what Word
/// 16's XPS (2026-12-24) has for the same documents: "BEFORE" over a line of "aa ", the drawing and " bb", over
/// "AFTER", all in Arial of 10pt on a Letter page with 1in margins.
/// </summary>
public class InlineShapeTests
{
    const string ten = """<w:sz w:val="20"/>""";
    const string noLine = "<a:ln><a:noFill/></a:ln>";
    const string rule = """<a:prstGeom prst="line"><a:avLst/></a:prstGeom>""";
    const string hexagon = """<a:prstGeom prst="hexagon"><a:avLst/></a:prstGeom>""";
    const string triangle = """<a:prstGeom prst="rtTriangle"><a:avLst/></a:prstGeom>""";
    const string pattern = """<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>""";
    const string gradient = """<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>""";

    static readonly string red = Solid("CC0000");
    static readonly (double, double, double, double) edges = (12, 18, 6, 9);

    public static IEnumerable<(string Name, string Drawing, int Mode, (float X, float Y, float Width, float Height)? Box, float Base, float On)> Standing()
    {
        yield return ("a colour", Inline(null, 100, 40, red + noLine), 15, (85.9f, 83.5f, 100, 40), 123.7f, 185.58f);
        yield return ("a gradient", Inline(null, 100, 40, gradient + noLine), 15, (85.9f, 83.5f, 100, 40), 123.7f, 185.58f);
        yield return ("a gradient in a group", InLine(Group(Shape(null, 100, 40, gradient + noLine), 150, 40), 150, 40), 15, (85.9f, 83.5f, 100, 40), 123.7f, 236.03f);
        yield return ("a gradient in a group drawn at half its size", InLine(Group(Shape(null, 100, 40, gradient + noLine), 150, 40).Replace("""<a:ext cx="1905000" cy="508000"/>""", """<a:ext cx="952500" cy="254000"/>"""), 75, 20), 15, (85.9f, 83.5f, 50, 20), 103.27f, 160.95f);

        // what draws nothing has its room all the same
        yield return ("nothing", Inline(null, 100, 40, "<a:noFill/>" + noLine), 15, null, 123.7f, 185.58f);
        yield return ("a group of nothing", InLine(Group(Shape(null, 100, 0, noLine, rule) + Shape(null, 100, 40, "<a:noFill/>" + noLine), 100, 40), 100, 40), 15, null, 123.7f, 185.58f);
        yield return ("an empty text box", Inline(Paragraph(""), 100, 40, "<a:noFill/>" + noLine), 15, null, 123.7f, 185.58f);

        // the room the file says its effects take, which a document of Word 2007 draws it twice in from
        yield return ("effects", Inline(null, 100, 40, red + noLine, edges: edges), 15, (97.9f, 101.5f, 100, 40), 150.73f, 203.6f);
        yield return ("effects in mode 12", Inline(null, 100, 40, red + noLine, edges: edges), 12, (109.9f, 119.5f, 100, 40), 150.73f, 203.6f);
        yield return ("effects of a gradient", Inline(null, 100, 40, gradient + noLine, edges: edges), 15, (97.9f, 101.5f, 100, 40), 150.73f, 203.6f);
        yield return ("effects of a gradient in mode 12", Inline(null, 100, 40, gradient + noLine, edges: edges), 12, (109.9f, 119.5f, 100, 40), 150.73f, 203.6f);
        yield return ("effects of a rule", Inline(null, 100, 0, Line(5), rule, edges: edges), 15, (97.9f, 101.5f, 100, 0), 110.47f, 203.6f);
        yield return ("effects of a rule in mode 12", Inline(null, 100, 0, Line(5), rule, edges: edges), 12, (109.9f, 119.5f, 100, 0), 110.47f, 203.6f);

        // a rule takes no height, however thick it is
        yield return ("a thin rule", Inline(null, 100, 0, Line(0.75), rule), 15, (85.9f, 92.88f, 100, 0), 93.07f, 185.58f);
        yield return ("a thick rule", Inline(null, 100, 0, Line(5), rule), 15, (85.9f, 92.88f, 100, 0), 93.07f, 185.58f);
        yield return ("a slanting rule", Inline(null, 100, 30, Line(3), rule), 15, (85.9f, 83.5f, 100, 30), 113.48f, 185.58f);

        // a quarter turn swaps the room it takes, but not in mode 12, and a lesser one leaves it
        yield return ("turned", Inline(null, 100, 40, red + noLine, turn: "rot=\"5400000\""), 15, (85.9f, 83.5f, 40, 100), 183.75f, 125.52f);
        yield return ("a gradient turned", Inline(null, 100, 40, gradient + noLine, turn: "rot=\"5400000\""), 15, (85.9f, 83.5f, 40, 100), 183.75f, 125.52f);
        yield return ("turned, effects", Inline(null, 100, 40, red + noLine, turn: "rot=\"5400000\"", edges: edges), 15, (97.9f, 101.5f, 40, 100), 210.75f, 143.55f);
        yield return ("turned, effects in mode 12", Inline(null, 100, 40, red + noLine, turn: "rot=\"5400000\"", edges: edges), 12, (139.9f, 89.5f, 40, 100), 150.73f, 203.6f);
        yield return ("turned by a third, effects in mode 12", Inline(null, 100, 40, red + noLine, turn: "rot=\"1800000\"", edges: edges), 12, (106.6f, 97.18f, 106.6f, 84.64f), 150.73f, 203.6f);
        yield return ("a rule turned", Inline(null, 100, 0, Line(3), rule, turn: "rot=\"5400000\""), 15, (85.9f, 83.5f, 0, 100), 183.75f, 85.58f);
        yield return ("a rule turned by a third", Inline(null, 100, 0, Line(3), rule, turn: "rot=\"1800000\""), 15, (92.6f, 67.88f, 86.6f, 50), 93.07f, 185.58f);
        yield return ("a gradient turned in its group", InLine(Group(Shape(null, 100, 40, gradient + noLine, turn: "rot=\"5400000\""), 150, 40), 150, 40), 15, (115.9f, 53.5f, 40, 100), 123.7f, 236.03f);
    }

    [Test]
    [MethodDataSource(nameof(Standing))]
    public async Task It_stands_in_its_line(string name, string drawing, int mode, (float X, float Y, float Width, float Height)? box, float baseline, float on)
    {
        var line = Layout(Around(drawing), mode: mode)[0].Items.OfType<PlacedLine>().Single(_ => _.Images.Count > 0);
        var drawn = line.Images.SelectMany(Seen).ToList();

        await Assert.That(drawn.Count).IsEqualTo(box == null ? 0 : 1).Because(name);
        if (box is var (x, y, width, height))
        {
            await Assert.That(drawn[0].X).IsEqualTo(x).Within(0.3).Because(name);
            await Assert.That(drawn[0].Y).IsEqualTo(y).Within(0.4).Because(name);
            await Assert.That(drawn[0].Width).IsEqualTo(width).Within(0.1).Because(name);
            await Assert.That(drawn[0].Height).IsEqualTo(height).Within(0.1).Because(name);
        }

        await Assert.That(line.Baseline).IsEqualTo(baseline).Within(0.6f).Because(name);
        await Assert.That(line.Runs[^1].X).IsEqualTo(on).Within(0.7f).Because(name);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task It_takes_any_fill(bool grouped)
    {
        await Assert.That(Filled(gradient).Shape.Gradient!.EndColorHex).IsEqualTo("0000FF");
        await Assert.That(Filled(pattern).Shape.Pattern!.ForeColorHex).IsEqualTo("FF0000");
        await Assert.That(Filled("", style: Style("", fill: 2, fillHex: "00CC00")).Shape.Gradient!.EndColorHex).IsEqualTo("00CC00");
        await Assert.That(Filled(gradient, hexagon).Shape.Subpaths!.Single().Count).IsEqualTo(6);

        // the picture of one shape: whole, cut to a hexagon, tiled, faint, flipped and turned
        await Assert.That(Pictured(Picture)).IsNull();
        await Assert.That(Pictured(Picture, hexagon)!.ClipSubpaths!.Single().Count).IsEqualTo(6);
        await Assert.That(Pictured(Picture.Replace("<a:stretch><a:fillRect/></a:stretch>", """<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>"""))!.Tile).IsNotNull();
        await Assert.That(Pictured(Picture.Replace("""<a:blip r:embed="picture"/>""", """<a:blip r:embed="picture"><a:alphaModFix amt="40000"/></a:blip>"""))!.Opacity).IsEqualTo(0.4);
        await Assert.That(Pictured(Picture, turn: "flipH=\"1\"")!.FlipHorizontal).IsTrue();
        await Assert.That(Pictured(Picture, turn: "rot=\"5400000\"")!.RotationDegrees).IsEqualTo(90);

        PlacedShape Filled(string look, string geometry = TextBoxProbe.Rectangle, string style = "") =>
            Items(look, geometry, style, "").OfType<PlacedShape>().Single();

        // one a GroupShape holds whole is null here
        PlacedImage? Pictured(string look, string geometry = TextBoxProbe.Rectangle, string turn = "") =>
            Items(look, geometry, "", turn).OfType<PlacedImage>().SingleOrDefault(_ => _.Data != null);

        IReadOnlyList<PlacedItem> Items(string look, string geometry, string style, string turn)
        {
            var shape = Shape(null, 100, 40, look + noLine, geometry, style, turn: turn);
            var drawing = grouped ? Group(Shape(null, 50, 40, red + noLine, x: 100) + shape, 150, 40) : shape;
            return Shapes(Layout(Around(InLine(drawing, grouped ? 150 : 100, 40)))[0]);
        }
    }

    [Test]
    public async Task A_group_takes_the_colour_its_members_style_gives()
    {
        var group = InLine(Group(Shape(null, 50, 40, noLine, style: Style("", fill: 1, fillHex: "00CC00")) + Shape(null, 50, 40, "<a:noFill/>" + noLine, style: Style("", fill: 1), x: 50), 100, 40), 100, 40);

        await Assert.That(Members(group).Select(_ => _.FillColorHex)).IsEquivalentTo(["00CC00", null]);
    }

    public static IEnumerable<(string Outline, string Style, string? Color, double Width, double Alpha)> Strokes()
    {
        yield return ("", Style("", line: 1, lineHex: "00CC00"), "00CC00", 0.5, 1);
        yield return ("", Style("", line: 2, lineHex: "00CC00"), "00CC00", 1, 1);
        yield return ("""<a:ln w="63500"/>""", Style("", line: 2, lineHex: "00CC00"), "00CC00", 5, 1);
        yield return ($"<a:ln>{Solid("0000FF")}</a:ln>", Style("", line: 2, lineHex: "00CC00"), "0000FF", 1, 1);
        yield return ($"<a:ln>{Solid("0000FF")}</a:ln>", "", "0000FF", 0.75, 1);
        yield return ("""<a:ln w="63500"><a:solidFill><a:srgbClr val="0000FF"><a:alpha val="40000"/></a:srgbClr></a:solidFill></a:ln>""", "", "0000FF", 5, 0.4);
        yield return ("", "", null, 0, 1);
        yield return ("", Style("", line: 0, lineHex: "00CC00"), null, 0, 1);
        yield return ("""<a:ln w="63500"/>""", "", null, 0, 1);
        yield return (noLine, Style("", line: 2, lineHex: "00CC00"), null, 0, 1);
    }

    [Test]
    [MethodDataSource(nameof(Strokes))]
    public async Task A_rule_is_drawn_with_what_it_or_its_style_says(string outline, string style, string? color, double width, double alpha)
    {
        string[] rules =
        [
            Inline(null, 100, 0, outline, rule, style),
            Inline(null, 100, 30, outline, rule, style),
            Inline(null, 100, 30, outline, """<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>""", style),
            InLine(Group(Shape(null, 100, 0, outline, rule, style), 100, 40), 100, 40)
        ];
        foreach (var drawn in rules.Select(_ => Members(_).Where(Draws).ToList()))
        {
            await Assert.That(drawn.Count).IsEqualTo(color == null ? 0 : 1);
            if (color != null)
            {
                await Assert.That((drawn[0].Geometry, drawn[0].ColorHex, drawn[0].LineWidthEmu / 12700, drawn[0].LineAlpha)).IsEqualTo((GroupShapeGeometry.Line, color, width, alpha));
            }
        }
    }

    [Test]
    [Arguments("flipH", true, false)]
    [Arguments("flipV", false, true)]
    public async Task It_is_flipped(string flip, bool horizontal, bool vertical)
    {
        foreach (var geometry in new[] {rule, triangle})
        {
            var shape = Members(Inline(null, 100, 40, red + Line(3), geometry, turn: $"{flip}=\"1\"")).Single();
            await Assert.That((shape.FlipHorizontal, shape.FlipVertical)).IsEqualTo((horizontal, vertical));
        }
    }

    [Test]
    public async Task A_pictures_outline_of_no_width_is_three_quarters_of_a_point()
    {
        var outlined = PictureOf(100, 40).Replace(TextBoxProbe.Rectangle, TextBoxProbe.Rectangle + $"<a:ln>{Solid("0000FF")}</a:ln>");
        var member = Members(InLine(Group(outlined, 100, 40), 100, 40)).Single();
        await Assert.That((member.ColorHex, member.LineWidthEmu)).IsEqualTo(("0000FF", 9525));

        // Alone in the line, and floating
        var page = Layout(Paragraph(InLine(outlined, 100, 40)) + Paragraph(Float(outlined, 100, 40)))[0];
        var alone = page.Items.OfType<PlacedLine>().SelectMany(_ => _.Images).Concat(page.Items.OfType<PlacedImage>()).ToList();
        await Assert.That(alone.Count).IsEqualTo(2);
        await Assert.That(alone.All(_ => _.Outline is {WidthPoints: 0.75, ColorHex: "0000FF"})).IsTrue();
    }

    [Test]
    public async Task In_a_header_its_picture_is_the_headers()
    {
        var shape = Shape(null, 100, 40, Picture.Replace("picture", "headerPicture") + noLine, hexagon);
        var page = Layout(Text("body"), Paragraph(InLine(shape, 100, 40)) + Paragraph(Float(Group(shape + Shape(null, 50, 40, red + noLine, x: 100), 150, 40), 150, 40)))[0];

        await Assert.That(Shapes(page).OfType<PlacedImage>().Count(_ => _ is {Data: not null, ClipSubpaths: not null})).IsEqualTo(2);
    }

    [Test]
    public async Task Every_painter_draws_it()
    {
        // From 72, 72: a gradient over 100pt, a picture of red cut to a hexagon beside it, whose corner is bare,
        // and a pattern of red on white under a line of its own
        var document = Parse(
            Paragraph(Inline(null, 100, 40, gradient + noLine) + Inline(null, 100, 40, Picture + noLine, hexagon)) +
            Paragraph(InLine(Group(Shape(null, 100, 40, pattern + noLine) + Shape(null, 50, 40, Solid("0000FF") + noLine, x: 100), 150, 40), 150, 40)));

        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            var (start, end) = (page.GetPixel(76, 90), page.GetPixel(168, 90));
            await Assert.That((start.Red > 200, start.Blue < 90, end.Red < 90, end.Blue > 200)).IsEqualTo((true, true, true, true)).Because(painter);

            await Assert.That((page.GetPixel(222, 92).Red, page.GetPixel(222, 92).Blue)).IsEqualTo(((byte) 255, (byte) 0)).Because(painter);
            await Assert.That(page.GetPixel(174, 74).Blue).IsEqualTo((byte) 255).Because(painter);

            var cells = Enumerable.Range(80, 80).Average(x => Enumerable.Range(120, 24).Average(y => (double) page.GetPixel(x, y).Blue));
            await Assert.That(cells).IsBetween(90, 165).Because(painter);
            await Assert.That((page.GetPixel(200, 130).Red, page.GetPixel(200, 130).Blue)).IsEqualTo(((byte) 0, (byte) 255)).Because(painter);
        }

        var svg = ShapePainters.Svg(document);
        await Assert.That(svg).Contains("<linearGradient");
        await Assert.That(svg).Contains("<pattern");
        await Assert.That(svg).Contains("<clipPath");
    }

    [Test]
    public async Task Html_draws_it_in_its_line()
    {
        var html = HtmlExporter.Export(Parse(Around(Inline(null, 100, 40, gradient + noLine))), new());
        string[] parts = ["aa </span><svg", "<linearGradient", "url(#shape-grad-", "</svg><span", " bb</span></p>"];
        await Assert.That(parts.Select(_ => html.IndexOf(_, StringComparison.Ordinal))).IsInOrder();
        await Assert.That(html).Contains(parts[0]);
        await Assert.That(html).Contains("""<svg style="width: 100pt; height: 40pt; overflow: visible" """);

        html = HtmlExporter.Export(Parse(Around(Inline(null, 100, 40, pattern + noLine))), new());
        await Assert.That(html).Contains("url(#shape-pattern-");
        html = HtmlExporter.Export(Parse(Around(Inline(null, 100, 40, Picture + noLine, hexagon))), new());
        await Assert.That(html).Contains("clip-path=\"url(#");
        await Assert.That(html).Contains("<image ");
    }

    // A box of no height is one a browser draws nothing in, so a rule's has its stroke's, in the scale of its
    // length: a turned one turns about its middle.
    [Test]
    public async Task Html_gives_a_rule_its_strokes_height()
    {
        var html = HtmlExporter.Export(Parse(Paragraph(Inline(null, 100, 0, Line(3), rule, turn: "rot=\"1800000\""))), new());

        await Assert.That(html).Contains("""<svg width="133" height="4" viewBox="0 0 1270000 38100" """);
        await Assert.That(html).Contains("""<line x1="0" y1="0" x2="1270000" y2="0" stroke="#0000ff" stroke-width="4" """);
        await Assert.That(html).DoesNotContain("stroke-linecap");

        html = HtmlExporter.Export(Parse(Paragraph(Inline(null, 0, 100, Line(3).Replace("<a:ln ", "<a:ln cap=\"sq\" "), rule))), new());
        await Assert.That(html).Contains("""<svg width="4" height="133" viewBox="0 0 38100 1270000" """);
        await Assert.That(html).Contains("""stroke-linecap="square" """.TrimEnd());
    }

    [Test]
    public async Task Markdown_writes_its_picture()
    {
        var cut = Shape(null, 100, 40, Picture + noLine, hexagon);
        var whole = Shape(null, 50, 40, Picture + noLine, x: 100);

        await Assert.That(Pictures(InLine(cut, 100, 40))).IsEqualTo(1);
        await Assert.That(Pictures(InLine(Group(cut + whole, 150, 40), 150, 40))).IsEqualTo(2);
        await Assert.That(Pictures(Inline(null, 100, 40, gradient))).IsEqualTo(0);

        static int Pictures(string drawing) =>
            MarkdownExporter.Export(Parse(Paragraph(drawing))).Split("![](data:image/png;base64,").Length - 1;
    }

    // A group that sizes to its text takes the box about its members, one that floats in it among them: 30.2pt of
    // text beside a gradient, or a turned picture, 50pt tall.
    [Test]
    public async Task A_group_has_room_for_it_beside_a_box_that_fits_its_text()
    {
        const string turned =
            """
            <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="9" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>
            <pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
            <pic:spPr><a:xfrm rot="10800000"><a:off x="1270000" y="0"/><a:ext cx="635000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>
            """;
        var text = Paragraph(Run("Hx one", ten)) + Paragraph(Run("Hx two", ten));
        foreach (var beside in new[] {Shape(null, 50, 50, gradient + noLine, x: 100), turned})
        {
            var group = Group(Shape(text, 100, 100, red, body: "<wps:bodyPr><a:spAutoFit/></wps:bodyPr>") + beside, 150, 100);
            var line = Layout(Around(InLine(group, 150, 100)))[0].Items.OfType<PlacedLine>().Single(_ => _.Images.Count > 0);

            await Assert.That(line.Images.Single().Height).IsEqualTo(50f).Within(0.05f).Because(beside);
        }
    }

    static string Around(string drawing) =>
        Paragraph(Run("BEFORE", ten)) + Paragraph(Run("aa ", ten) + drawing + Run(" bb", ten)) + Paragraph(Run("AFTER", ten));

    static IReadOnlyList<GroupShape> Members(string drawing) =>
        Parse(Paragraph(drawing)).Elements.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!.Shapes;

    // As the painters have it: a line without a width is 0.75pt wide
    static bool Draws(GroupShape shape) =>
        shape.Geometry == GroupShapeGeometry.Line ||
        shape.LineWidthEmu > 0 ||
        shape.FillColorHex != null ||
        shape.ImageData != null;

    // The boxes of what an image draws, as they are seen: a turned one's about it.
    static IEnumerable<(double X, double Y, double Width, double Height)> Seen(PlacedImage image)
    {
        if (image.Composed is { } composed)
        {
            return composed.SelectMany(item => item switch
            {
                PlacedImage inner => Seen(inner),
                PlacedShape shape => [Turned(shape.X, shape.Y, shape.Width, shape.Height, shape.Shape.RotationDegrees)],
                _ => Enumerable.Empty<(double, double, double, double)>()
            });
        }

        var group = image.ShapeGroup!;
        var (scaleX, scaleY) = (image.Width / group.ChildExtentX, image.Height / group.ChildExtentY);
        return group.Shapes.Where(Draws).Select(_ => Turned(image.X + _.X * scaleX, image.Y + _.Y * scaleY, _.Width * scaleX, _.Height * scaleY, group.RotationDegrees));
    }

    static (double X, double Y, double Width, double Height) Turned(double x, double y, double width, double height, double degrees)
    {
        var (sine, cosine) = Math.SinCos(degrees * Math.PI / 180);
        var across = Math.Abs(width * cosine) + Math.Abs(height * sine);
        var down = Math.Abs(width * sine) + Math.Abs(height * cosine);
        return (x + (width - across) / 2, y + (height - down) / 2, across, down);
    }
}
