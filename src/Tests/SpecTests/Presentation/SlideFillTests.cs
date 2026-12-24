/// <summary>
/// What a shape style (<c>p:style</c>) paints a slide shape with, and the fill and outline behind its
/// text. The numbers are PowerPoint 16's, read off its export of a deck whose theme declares its line
/// and fill styles large and unlike each other (2026-12-24).
/// </summary>
public class SlideFillTests
{
    const string gradient = """<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>""";

    static string Style(int line, int fill) =>
        $"""<p:style><a:lnRef idx="{line}"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="{fill}"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>""";

    // Index 0 is "no style" for both lists, whatever colour the reference carries.
    [Test]
    public async Task Style_index_zero_paints_nothing()
    {
        await Assert.That(TestDeck.Parse(TestDeck.Shape("", style: Style(0, 0)))).IsEmpty();

        var filled = (FloatingShapeElement) TestDeck.Parse(TestDeck.Shape("", style: Style(0, 1))).Single();
        await Assert.That(filled.FillColorHex).IsEqualTo("4472C4");
        await Assert.That(filled.LineColorHex).IsNull();

        var outlined = (FloatingShapeElement) TestDeck.Parse(TestDeck.Shape("", style: Style(1, 0))).Single();
        await Assert.That(outlined.FillColorHex).IsNull();
        await Assert.That(outlined.LineColorHex).IsEqualTo("ED7D31");
    }

    [Test]
    public async Task Style_index_zero_paints_nothing_behind_text()
    {
        var box = (FloatingTextBoxElement) TestDeck.Parse(TestDeck.Shape("", "Text", Style(0, 0))).Single();

        await Assert.That(box.BackgroundColorHex).IsNull();
        await Assert.That(box.LineColorHex).IsNull();
    }

    // An outline of its own with no a:ln/@w takes the referenced style's width too, and without a
    // reference DrawingML's 0.75pt.
    [Test]
    [Arguments("", 3, 6d)]
    [Arguments("""<a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>""", 3, 6d)]
    [Arguments("""<a:ln w="25400"/>""", 3, 2d)]
    [Arguments("""<a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>""", 0, 0.75)]
    public async Task Line_width_comes_from_the_themes_line_style(string line, int index, double expected)
    {
        var slide = new TestSlide(TestDeck.Shape(line, style: Style(index, 0)))
        {
            LineWidths = [1, 3, 6]
        };

        var shape = (FloatingShapeElement) TestDeck.Parse(slide)[0].Single();

        await Assert.That(shape.LineWidthPoints).IsEqualTo(expected);
    }

    // The theme's fill style is what the reference points at, with the reference's colour in place of
    // its phClr. 1000 is the background fills' own "none", and 1001 on index them.
    [Test]
    public async Task Style_fill_comes_from_the_themes_fill_styles()
    {
        const string half = """<a:solidFill><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:solidFill>""";
        const string shaded = """<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>""";
        const string plain = """<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>""";

        FloatingShapeElement? Fill(int index) =>
            (FloatingShapeElement?) TestDeck.Parse(
                new TestSlide(TestDeck.Shape("", style: Style(0, index)))
                {
                    Fills = plain + half + shaded,
                    BackgroundFills = half + plain + plain
                })[0].SingleOrDefault();

        await Assert.That(Fill(1)!.FillColorHex).IsEqualTo("4472C4");
        await Assert.That(Fill(2)!.FillColorHex).IsEqualTo("203864");
        await Assert.That(Fill(3)!.Gradient!.StartColorHex).IsEqualTo("4472C4");
        await Assert.That(Fill(3)!.Gradient!.EndColorHex).IsEqualTo("203864");
        await Assert.That(Fill(1000)).IsNull();
        await Assert.That(Fill(1001)!.FillColorHex).IsEqualTo("203864");
    }

    // Only two opaque stops at the ends blend in gamma 2.2 (GradientBlend); the rest blend plainly.
    [Test]
    [Arguments("100000", 0, 100000, true)]
    [Arguments("100000", 20000, 100000, false)]
    [Arguments("50000", 0, 100000, false)]
    public async Task Gradient_blend_depends_on_its_stops(string alpha, int first, int last, bool eased)
    {
        var fill = $"""<a:gradFill><a:gsLst><a:gs pos="{first}"><a:srgbClr val="FF0000"><a:alpha val="{alpha}"/></a:srgbClr></a:gs><a:gs pos="{last}"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>""";

        var shape = (FloatingShapeElement) TestDeck.Parse(TestDeck.Shape(fill)).Single();

        await Assert.That(shape.Gradient!.AllStops.Any(_ => _ is {Position: 0.5, ColorHex: "BA00BA"})).IsEqualTo(eased);
    }

    [Test]
    public async Task Gradient_and_dash_stay_behind_text()
    {
        var box = (FloatingTextBoxElement) TestDeck.Parse(TestDeck.Shape(
            gradient + """<a:ln w="25400"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="dash"/></a:ln>""",
            "Text")).Single();

        await Assert.That(box.Gradient!.StartColorHex).IsEqualTo("FF0000");
        await Assert.That(box.Gradient!.EndColorHex).IsEqualTo("0000FF");

        var chrome = box.Chrome()!;
        await Assert.That(chrome.Gradient).IsSameReferenceAs(box.Gradient);
        await Assert.That(chrome.LineDashPattern).IsNotNull();
    }

    [Test]
    public async Task Gradient_behind_text_is_drawn_and_exported()
    {
        using var stream = TestDeck.Build(new TestSlide(TestDeck.Shape(gradient, "Text")));
        var deck = PowerPointConverter.Parse(stream, null);
        var layout = new Fragmenter(LayoutTestFonts.Measurer, deck.Compatibility).Layout(deck.Elements, deck.PageSettings);

        await Assert.That(layout.Pages[0].Items.OfType<PlacedShape>().Single().Shape.Gradient).IsNotNull();
        await Assert.That(HtmlExporter.Export(deck, new())).Contains("<linearGradient");
    }
}
