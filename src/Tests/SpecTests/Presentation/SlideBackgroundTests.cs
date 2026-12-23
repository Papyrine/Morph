/// <summary>
/// What a slide stands on (<c>p:bg</c>), and pictures filling its shapes. Checked against PowerPoint 16's
/// export of a deck with a picture background stretched, zoomed, tiled and translucent (2026-12-24).
/// </summary>
public class SlideBackgroundTests
{
    static string Background(string fill) =>
        $"""<p:bg><p:bgPr>{fill}<a:effectLst/></p:bgPr></p:bg>""";

    static string Picture(string placement) =>
        $"""<a:blipFill><a:blip r:embed="rIdPicture"/>{placement}</a:blipFill>""";

    const string stretch = "<a:stretch><a:fillRect/></a:stretch>";

    static List<DocumentElement> Slide(string background, string shapes = "") =>
        TestDeck.Parse(new TestSlide(shapes)
        {
            Background = background,
            Picture = TestDeck.Png(120, 60)
        })[0];

    [Test]
    public async Task Picture_background_covers_the_slide()
    {
        var picture = (FloatingImageElement) Slide(Background(Picture(stretch))).Single();

        await Assert.That((picture.HorizontalPositionPoints, picture.VerticalPositionPoints)).IsEqualTo((0d, 0d));
        await Assert.That((picture.WidthPoints, picture.HeightPoints)).IsEqualTo((720d, 540d));
        await Assert.That(picture.Crop).IsNull();
    }

    [Test]
    public async Task Tiled_picture_background_repeats()
    {
        var background = (FloatingShapeElement) Slide(Background(Picture("""<a:tile tx="0" ty="0" sx="200000" sy="200000" algn="tl"/>"""))).Single();

        await Assert.That(background.ImageData).IsNotNull();
        await Assert.That(background.ImageTile!.WidthPoints).IsEqualTo(180).Within(0.1);
        await Assert.That(background.ImageTile!.HeightPoints).IsEqualTo(90).Within(0.1);
    }

    // The theme fill a background reference points at, in the reference's colour, wherever in the chain
    // the reference stands.
    [Test]
    public async Task Background_reference_paints_the_themes_fill()
    {
        const string plain = """<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>""";
        const string shaded = """<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>""";

        var background = (FloatingShapeElement) TestDeck.Parse(new TestSlide("")
        {
            MasterBackground = """<p:bg><p:bgRef idx="1003"><a:schemeClr val="accent1"/></p:bgRef></p:bg>""",
            BackgroundFills = plain + plain + shaded
        })[0].Single();

        await Assert.That(background.Gradient!.StartColorHex).IsEqualTo("4472C4");
        await Assert.That(background.Gradient!.EndColorHex).IsEqualTo("203864");
    }

    // The shape shows the part of the picture behind it, so what stood between the two is covered.
    [Test]
    public async Task Use_background_fill_shows_the_background_picture_through()
    {
        var slide = Slide(Background(Picture(stretch)), TestDeck.Shape("", "Text").Replace("<p:sp>", "<p:sp useBgFill=\"1\">"));

        var through = (FloatingImageElement) slide[1];
        await Assert.That(through.WidthPoints).IsEqualTo(200);
        await Assert.That(through.Crop!.Left).IsEqualTo(0);
        await Assert.That(through.Crop!.Right).IsEqualTo(1 - 200d / 720).Within(1e-9);
        await Assert.That(through.Crop!.Bottom).IsEqualTo(1 - 100d / 540).Within(1e-9);
        await Assert.That(slide[2]).IsTypeOf<FloatingTextBoxElement>();
    }

    [Test]
    public async Task Picture_filled_shape_keeps_its_text_and_outline()
    {
        const string line = """<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>""";
        var withText = Slide("", TestDeck.Shape(Picture(stretch) + line, "Text"));
        var alone = Slide("", TestDeck.Shape(Picture("""<a:stretch><a:fillRect l="-50000"/></a:stretch>""") + line));

        await Assert.That(withText[0]).IsTypeOf<FloatingImageElement>();
        await Assert.That(((FloatingTextBoxElement) withText[1]).LineColorHex).IsEqualTo("FF0000");
        await Assert.That(((FloatingImageElement) alone[0]).Crop!.Left).IsEqualTo(1d / 3).Within(1e-9);
        await Assert.That(((FloatingShapeElement) alone[1]).LineColorHex).IsEqualTo("FF0000");
    }

    // A shape hidden in the selection pane is not drawn on a layout or a master either.
    [Test]
    public async Task Hidden_layout_shapes_are_not_drawn()
    {
        const string fill = """<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>""";
        var slides = TestDeck.Parse(new TestSlide("")
        {
            LayoutShapes = TestDeck.Shape(fill, attributes: "hidden=\"1\"") + TestDeck.Shape(fill.Replace("00FF00", "0000FF"))
        });

        await Assert.That(((FloatingShapeElement) slides[0].Single()).FillColorHex).IsEqualTo("0000FF");
    }
}
