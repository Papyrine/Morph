using static TextBoxProbe;

/// <summary>
/// What a Word shape's style gives it (<c>wps:style</c>) where its own properties are silent: the theme's fill
/// that <c>a:fillRef</c> points at, in the reference's colour, and the theme's line of <c>a:lnRef</c>. A box in
/// front of the text with only those was drawn bare, a shape there not at all, and a gradient of the theme's as
/// one colour. Read from Word 16's XPS (2026-12-24): a floating shape, one behind the text and one in a group,
/// with text and without, all came out alike.
/// </summary>
public class WordShapeFillTests
{
    const string noLine = "<a:ln><a:noFill/></a:ln>";

    static readonly string filled = Style("", fill: 1, line: 2, fillHex: "00CC00", lineHex: "CC0000");

    public static IEnumerable<string> Places() =>
        ["front", "behind", "group", "group behind"];

    [Test]
    [MethodDataSource(nameof(Places))]
    public async Task Its_fill_and_its_line_are_drawn(string place)
    {
        foreach (var content in Contents())
        {
            var shape = Drawn(place, content, "", Style("", fill: 1, line: 3, fillHex: "00CC00", lineHex: "CC0000"));

            await Assert.That(shape.FillColorHex).IsEqualTo("00CC00");
            await Assert.That(shape.Gradient).IsNull();
            await Assert.That(shape.LineColorHex).IsEqualTo("CC0000");
            await Assert.That(shape.LineWidthPoints).IsEqualTo(1.5);
        }
    }

    [Test]
    [MethodDataSource(nameof(Places))]
    public async Task The_index_picks_the_themes_fill(string place)
    {
        foreach (var content in Contents())
        {
            var second = Drawn(place, content, noLine, Style("", fill: 2, fillHex: "00CC00")).Gradient!;
            await Assert.That((second.StartColorHex, second.EndColorHex)).IsEqualTo(("FFFFFF", "00CC00"));

            var third = Drawn(place, content, noLine, Style("", fill: 3, fillHex: "00CC00")).Gradient!;
            await Assert.That((third.StartColorHex, third.EndColorHex)).IsEqualTo(("00CC00", "000000"));

            await Assert.That(Shapes(Layout(Body(place, content, noLine, Style("", fillHex: "00CC00")))[0])).IsEmpty();
        }
    }

    [Test]
    [MethodDataSource(nameof(Places))]
    public async Task What_the_shape_says_wins(string place)
    {
        foreach (var content in Contents())
        {
            var own = Drawn(place, content, Solid("FFFFCC") + Line(3), filled);
            await Assert.That((own.FillColorHex, own.LineColorHex, own.LineWidthPoints)).IsEqualTo(("FFFFCC", "0000FF", 3));

            // The two halves of a line stand in for each other.
            var wide = Drawn(place, content, """<a:ln w="63500"/>""", filled);
            await Assert.That((wide.LineColorHex, wide.LineWidthPoints)).IsEqualTo(("CC0000", 5));
            var blue = Drawn(place, content, $"<a:ln>{Solid("0000FF")}</a:ln>", filled);
            await Assert.That((blue.LineColorHex, blue.LineWidthPoints)).IsEqualTo(("0000FF", 1));

            await Assert.That(Shapes(Layout(Body(place, content, "<a:noFill/>" + noLine, filled))[0])).IsEmpty();
        }
    }

    [Test]
    [MethodDataSource(nameof(Places))]
    public async Task A_picture_fills_a_box_of_text_within_its_frame(string place)
    {
        foreach (var content in Contents())
        {
            var page = Layout(Body(place, content, Picture + Line(3), filled))[0];
            var items = Shapes(page);

            await Assert.That(items.Count).IsEqualTo(2);
            await Assert.That(items[0]).IsTypeOf<PlacedImage>();
            await Assert.That((items[0].X, items[0].Width)).IsEqualTo((72f, 200f));
            var frame = ((PlacedShape) items[1]).Shape;
            await Assert.That((frame.HasFill, frame.LineColorHex, frame.LineWidthPoints)).IsEqualTo((false, "0000FF", 3));
            await Assert.That(Lines(page).Any(_ => _.Text == "in the box")).IsEqualTo(content != null);
        }
    }

    [Test]
    public async Task A_line_of_no_width_anywhere_is_three_quarters_of_a_point()
    {
        var shape = Drawn("front", null, $"<a:ln>{Solid("0000FF")}</a:ln>", "");

        await Assert.That((shape.LineColorHex, shape.LineWidthPoints)).IsEqualTo(("0000FF", 0.75));
    }

    [Test]
    public async Task A_box_behind_the_text_is_filled_once()
    {
        // A second copy under it darkened a fill that lets the page through.
        var half = """<a:solidFill><a:srgbClr val="CC0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>""";
        foreach (var place in Places())
        {
            await Assert.That(Drawn(place, Text("in the box"), half + noLine, "").FillAlpha).IsEqualTo(0.5);
        }
    }

    [Test]
    public async Task A_fill_of_one_percent_is_drawn()
    {
        // labels/04's hexagons are drawn so by Word, behind the text and in a group.
        var faint = """<a:solidFill><a:schemeClr val="tx1"><a:alpha val="1000"/></a:schemeClr></a:solidFill>""";
        foreach (var place in Places())
        {
            var shape = Drawn(place, null, faint + noLine, filled);

            await Assert.That((shape.FillColorHex, shape.FillAlpha)).IsEqualTo(("000000", 0.01));
        }
    }

    [Test]
    // black on average to 58 levels of 255 turns the text white, and to 60 does not, either way round
    [Arguments("000000", 100000, "747474", "FFFFFF")]
    [Arguments("000000", 100000, "787878", null)]
    [Arguments("747474", 100000, "000000", "FFFFFF")]
    [Arguments("787878", 100000, "000000", null)]
    public async Task Automatic_text_goes_by_a_gradients_average(string from, int at, string to, string? expected) =>
        await Assert.That(TextColor(Gradient((0, from), (at, to)))).IsEqualTo(expected);

    [Test]
    [Arguments(10000)]
    [Arguments(50000)]
    [Arguments(90000)]
    public async Task Wherever_the_middle_of_one_stands(int middle)
    {
        await Assert.That(TextColor(Gradient((0, "000000"), (middle, "505050"), (100000, "000000")))).IsEqualTo("FFFFFF");
        await Assert.That(TextColor(Gradient((0, "000000"), (middle, "787878"), (100000, "000000")))).IsNull();
    }

    [Test]
    [Arguments("pct20", "FFFFFF")]
    [Arguments("pct25", null)]
    public async Task Automatic_text_goes_by_a_patterns_average(string pattern, string? expected) =>
        await Assert.That(TextColor($"""<a:pattFill prst="{pattern}"><a:fgClr><a:srgbClr val="FFFFFF"/></a:fgClr><a:bgClr><a:srgbClr val="000000"/></a:bgClr></a:pattFill>""")).IsEqualTo(expected);

    [Test]
    public async Task Automatic_text_is_black_on_a_black_fill_of_the_styles()
    {
        await Assert.That(TextColor("", Style("", fill: 1))).IsNull();
        await Assert.That(TextColor("", Style("""<a:srgbClr val="FFFFFF"/>""", fill: 1))).IsEqualTo("FFFFFF");
    }

    static IEnumerable<string?> Contents() =>
        [null, Text("in the box")];

    static string Gradient(params (int Position, string Hex)[] stops) =>
        $"""<a:gradFill><a:gsLst>{string.Concat(stops.Select(_ => $"""<a:gs pos="{_.Position}"><a:srgbClr val="{_.Hex}"/></a:gs>"""))}</a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>""";

    static string? TextColor(string fill, string style = "") =>
        Lines(Layout(Paragraph(Box(Text("in the box"), look: fill + noLine, style: style)))[0]).Single().Color;

    static string Body(string place, string? content, string look, string style) =>
        Paragraph(
            Run("ANCHOR") +
            Float(
                place.StartsWith("group")
                    ? Group(Shape(content, 200, 40, look, style: style, y: 20), 200, 60)
                    : Shape(content, 200, 60, look, style: style),
                200,
                60,
                behind: place.EndsWith("behind")));

    static FloatingShapeElement Drawn(string place, string? content, string look, string style) =>
        ((PlacedShape) Shapes(Layout(Body(place, content, look, style))[0]).Single()).Shape;
}
