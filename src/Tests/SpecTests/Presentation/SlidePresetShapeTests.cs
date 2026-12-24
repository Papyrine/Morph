/// <summary>
/// Preset shapes on a slide, as PowerPoint 16 drew probe decks of them (2026-12-24): their outlines, the text
/// in them, their flips, the bent and curved connectors, and pictures cut to a preset.
/// </summary>
public class SlidePresetShapeTests
{
    const string blue = """<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>""";
    const string black = """<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>""";
    const string noInsets = """<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>""";

    static List<FloatingShapeElement> Drawn(string shapes)
    {
        using var stream = TestDeck.Build(new TestSlide(shapes));
        var deck = PowerPointConverter.Parse(stream, null);
        return
        [
            .. new Fragmenter(LayoutTestFonts.Measurer, deck.Compatibility)
                .Layout(deck.Elements, deck.PageSettings)
                .Pages[0].Items.OfType<PlacedShape>().Select(_ => _.Shape)
        ];
    }

    static string Turned(string shape, string attributes) =>
        shape.Replace("<a:xfrm>", $"<a:xfrm {attributes}>");

    static string Connector(string preset, string attributes = "") =>
        $"""
         <p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="Connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
         <p:spPr><a:xfrm {attributes}><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom>
         <a:ln w="25400"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>
         """;

    // Arrows and callouts filled their box
    [Test]
    public async Task A_shape_and_a_text_box_take_the_presets_outline()
    {
        var shape = (FloatingShapeElement) TestDeck.Parse(TestDeck.Shape(blue, preset: "rightArrow")).Single();
        var box = (FloatingTextBoxElement) TestDeck.Parse(TestDeck.Shape(blue, "Text", preset: "rightArrow")).Single();

        await Assert.That(shape.Subpaths![0]).Contains((0.75, 0.25));
        await Assert.That(box.Subpaths![0]).Contains((0.75, 0.25));
    }

    [Test]
    [Arguments("")]
    [Arguments("Text")]
    public async Task A_can_is_painted_in_three_parts(string text)
    {
        var parts = Drawn(TestDeck.Shape(blue + black, text, preset: "can"));

        await Assert.That(parts.Select(_ => (_.FillColorHex, _.LineColorHex))).IsEquivalentTo(
        [
            ("4472C4", null),
            ("8FAADC", (string?) null),
            (null, "000000")
        ]);
    }

    // What paints nothing is no part: a can without an outline has two, and one without a fill the outline.
    [Test]
    public async Task A_part_that_shows_nothing_is_not_drawn()
    {
        await Assert.That(Drawn(TestDeck.Shape(blue, preset: "can"))).Count().IsEqualTo(2);
        await Assert.That(Drawn(TestDeck.Shape(black, preset: "can"))).Count().IsEqualTo(1);
    }

    // The arrow of 200 by 100pt has its shaft from 25 to 75pt down, and its text runs into the head to 175.
    [Test]
    public async Task Text_is_set_in_the_shaft_of_an_arrow()
    {
        var box = (FloatingTextBoxElement) TestDeck.Parse(TestDeck.Shape(blue, "Text", preset: "rightArrow", textBody: noInsets)).Single();

        await Assert.That(box.Insets).IsEqualTo(new WordArtInsets(0, 25, 25, 25));
    }

    // PowerPoint mirrors a flipped shape and never its text; flipped upside down, the text turns over too.
    [Test]
    [Arguments("""flipH="1" """, 0, true)]
    [Arguments("""flipV="1" """, 180, true)]
    [Arguments("""flipH="1" flipV="1" rot="1800000" """, 210, false)]
    public async Task A_flipped_shape_keeps_its_text_readable(string flips, double rotation, bool mirrored)
    {
        var shape = Turned(TestDeck.Shape(blue, "Text", preset: "rightArrow", textBody: noInsets), flips);
        var box = (FloatingTextBoxElement) TestDeck.Parse(shape).Single();

        await Assert.That(box.RotationDegrees).IsEqualTo(rotation);
        await Assert.That(box.Subpaths![0]).Contains((mirrored ? 0.25 : 0.75, 0.25));
        await Assert.That(box.Insets.Left).IsEqualTo(mirrored ? 25 : 0);
        await Assert.That(box.Insets.Right).IsEqualTo(mirrored ? 0 : 25);
    }

    // Text taller than its shape hangs over both ends when it is centred and over the top when it stands at
    // the foot; it started at the top whatever its anchor.
    [Test]
    [Arguments("t")]
    [Arguments("ctr")]
    [Arguments("b")]
    public async Task Text_too_tall_for_its_shape_keeps_its_anchor(string anchor)
    {
        const string line = "<a:p><a:r><a:rPr sz=\"4000\"/><a:t>Line</a:t></a:r></a:p>";
        var shape = TestDeck.Shape(blue, "Line", textBody: $"""<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"/>""")
            .Replace("</p:txBody>", $"{line}{line}{line}</p:txBody>");
        using var stream = TestDeck.Build(new TestSlide(shape));
        var deck = PowerPointConverter.Parse(stream, null);
        var lines = new Fragmenter(LayoutTestFonts.Measurer, deck.Compatibility)
            .Layout(deck.Elements, deck.PageSettings)
            .Pages[0].Items.OfType<PlacedLine>().ToList();
        var top = lines[0].Y;
        var bottom = lines[^1].Y + lines[^1].Height;

        await Assert.That(bottom - top).IsGreaterThan(130);
        await Assert.That(anchor switch
        {
            "t" => top,
            "ctr" => (top + bottom) / 2 - 50,
            _ => bottom - 100
        }).IsEqualTo(0).Within(0.5f);
    }

    // A connector ran straight from corner to corner whatever its preset
    [Test]
    public async Task A_bent_connector_goes_round_its_corners()
    {
        var line = TestDeck.Parse(Connector("bentConnector3")).OfType<FloatingShapeElement>().Single(_ => _.LineColorHex != null);
        var path = line.Subpaths!.Single();

        await Assert.That(line.OpenOutline).IsTrue();
        await Assert.That(path).Count().IsEqualTo(4);
        await Assert.That(path[1]).IsEqualTo((0.5, 0));
        await Assert.That(path[2]).IsEqualTo((0.5, 1));
        // The line stops short of its arrowhead
        await Assert.That(path[3].X).IsBetween(0.9, 0.999);
        await Assert.That(path[3].Y).IsEqualTo(1);
    }

    // The head stands at the connector's end and points along its last stretch: down, for bentConnector2.
    [Test]
    public async Task A_connectors_arrowhead_points_along_its_last_stretch()
    {
        var head = TestDeck.Parse(Connector("bentConnector2")).OfType<FloatingShapeElement>().Single(_ => _.LineColorHex == null);
        var points = head.Subpaths!.Single()
            .Select(_ => (X: head.HorizontalPositionPoints + _.X * head.WidthPoints, Y: head.VerticalPositionPoints + _.Y * head.HeightPoints))
            .ToList();
        var tip = points.MaxBy(_ => _.Y);

        await Assert.That(tip.X).IsEqualTo(300).Within(0.01);
        await Assert.That(tip.Y).IsEqualTo(200).Within(0.01);
        await Assert.That(points.Count(_ => Math.Abs(_.Y - points.Min(point => point.Y)) < 0.01)).IsEqualTo(2);
    }

    [Test]
    public async Task A_picture_is_cut_to_its_preset()
    {
        var slide = new TestSlide(
            $"""
             <p:pic><p:nvPicPr><p:cNvPr id="5" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
             <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom></p:spPr></p:pic>
             """)
        {
            Picture = TestDeck.Png(4, 2)
        };

        var picture = (FloatingImageElement) TestDeck.Parse(slide)[0].Single();

        await Assert.That(picture.ClipSubpaths![0]).Contains((0.75, 0.25));
    }

    // The export's SVG closed every outline: a connector had a line back to where it began.
    [Test]
    public async Task Html_leaves_an_open_outline_open()
    {
        using var connector = TestDeck.Build(new TestSlide(Connector("bentConnector3")));
        var paths = PowerPointConverter.ConvertToHtml(connector, new())
            .Split("<path d=\"")
            .Skip(1)
            .Select(_ => _[.._.IndexOf('"')])
            .ToList();

        await Assert.That(paths.Count(_ => _.EndsWith('Z'))).IsEqualTo(1);
        await Assert.That(paths.Count(_ => !_.EndsWith('Z'))).IsEqualTo(1);

        using var can = TestDeck.Build(new TestSlide(TestDeck.Shape(blue + black, preset: "can")));
        await Assert.That(PowerPointConverter.ConvertToHtml(can, new())).Contains("fill=\"#8faadc\"");
    }
}
