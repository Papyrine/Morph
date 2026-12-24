/// <summary>
/// <c>a:gradFill</c> with an <c>a:path</c> read from a slide: where it runs from, over and out to
/// (PowerPoint 16, 2026-12-24).
/// </summary>
public class PathGradientTests
{
    static string Fill(string path, string attributes = "", string tile = "") =>
        $"""<a:gradFill {attributes}><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="40000"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst>{path}{tile}</a:gradFill>""";

    static GradientFill Gradient(string fill, string preset = "rect") =>
        ((FloatingShapeElement) TestDeck.Parse(TestDeck.Shape(fill, preset: preset)).Single()).Gradient!;

    // The enumeration is internal, so its name stands for it in a test's arguments
    [Test]
    [Arguments("circle", nameof(GradientPath.Circle))]
    [Arguments("rect", nameof(GradientPath.Rectangle))]
    [Arguments("shape", nameof(GradientPath.Outline))]
    public async Task A_path_and_its_focus(string path, string expected)
    {
        var gradient = Gradient(Fill($"""<a:path path="{path}"><a:fillToRect l="30000" t="20000" r="70000" b="80000"/></a:path>"""));

        await Assert.That(gradient.Path.ToString()).IsEqualTo(expected);
        await Assert.That(gradient.Focus).IsEqualTo(new GradientBox(0.3, 0.2, 0.7, 0.8));
        await Assert.That(gradient.AllStops.Select(_ => _.Position)).IsEquivalentTo([0, 0.4, 1]);
    }

    // No a:fillToRect is the middle, and one that gives a side no number is at that side
    [Test]
    [Arguments("""<a:path path="circle"/>""", 0.5, 0.5, 0.5, 0.5)]
    [Arguments("""<a:path path="circle"><a:fillToRect/></a:path>""", 0, 0, 0, 0)]
    [Arguments("""<a:path path="circle"><a:fillToRect l="100000" t="100000"/></a:path>""", 1, 1, 0, 0)]
    public async Task A_focus_left_out(string path, double left, double top, double right, double bottom) =>
        await Assert.That(Gradient(Fill(path)).Focus).IsEqualTo(new GradientBox(left, top, right, bottom));

    // The corner gradients of PowerPoint's own gallery run over a box twice the shape's
    [Test]
    public async Task A_box_that_reaches_outside_the_shape()
    {
        var gradient = Gradient(Fill(
            """<a:path path="circle"><a:fillToRect l="100000" t="100000"/></a:path>""",
            tile: """<a:tileRect r="-100000" b="-100000"/>"""));

        await Assert.That(gradient.Tile).IsEqualTo(new GradientBox(0, 0, -1, -1));
    }

    // PowerPoint, Word and Excel repeat it mirrored whatever @flip says, no flip included (2026-12-24)
    [Test]
    [Arguments("""<a:lin ang="0"/>""", "none")]
    [Arguments("""<a:lin ang="0"/>""", "xy")]
    [Arguments("""<a:path path="rect"/>""", "x")]
    public async Task A_box_over_a_part_of_the_shape(string path, string flip)
    {
        var gradient = Gradient(Fill(path, $"flip=\"{flip}\"", """<a:tileRect l="50000" t="20000" r="-10000"/>"""));

        await Assert.That(gradient.Tile).IsEqualTo(new GradientBox(0.5, 0.2, -0.1, 0));
    }

    [Test]
    [Arguments("", true)]
    [Arguments("rotWithShape=\"1\"", true)]
    [Arguments("rotWithShape=\"0\"", false)]
    public async Task A_gradient_turns_with_its_shape_unless_it_says_not(string attributes, bool expected) =>
        await Assert.That(Gradient(Fill("""<a:lin ang="0"/>""", attributes)).TurnsWithShape).IsEqualTo(expected);

    // PowerPoint follows the outline of a triangle, a star and a can, and draws a circle's gradient in an
    // arrow, a donut and any freeform
    [Test]
    [Arguments("triangle", nameof(GradientPath.Outline))]
    [Arguments("star5", nameof(GradientPath.Outline))]
    [Arguments("can", nameof(GradientPath.Outline))]
    [Arguments("rightArrow", nameof(GradientPath.Circle))]
    [Arguments("donut", nameof(GradientPath.Circle))]
    public async Task Some_shapes_outlines_are_not_followed(string preset, string expected) =>
        await Assert.That(Gradient(Fill("""<a:path path="shape"/>"""), preset).Path.ToString()).IsEqualTo(expected);

    [Test]
    public async Task A_freeforms_outline_is_not_followed()
    {
        const string freeform = """<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="0"/></a:lnTo><a:lnTo><a:pt x="50" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>""";
        var shape = TestDeck.Shape(Fill("""<a:path path="shape"/>"""))
            .Replace("""<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""", freeform);

        await Assert.That(((FloatingShapeElement) TestDeck.Parse(shape).Single()).Gradient!.Path.ToString())
            .IsEqualTo(nameof(GradientPath.Circle));
    }

    // Two opaque stops blend in gamma 2.2 along a path as they do along a line
    [Test]
    public async Task Two_stops_blend_as_a_lines_do()
    {
        const string stops = """<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst>""";
        var path = Gradient(stops + """<a:path path="circle"/></a:gradFill>""");
        var line = Gradient(stops + """<a:lin ang="0"/></a:gradFill>""");

        await Assert.That(path.AllStops).IsEquivalentTo(line.AllStops);
        await Assert.That(path.AllStops.Single(_ => _.Position == 0.5).ColorHex).IsEqualTo("BABABA");
    }

    // A shape on the slide's own background shows the part of the slide's gradient that is behind it, however
    // the shape is turned: the gradient's box is the slide
    [Test]
    [Arguments("")]
    [Arguments("rot=\"1800000\"")]
    public async Task Background_filled_shape_is_a_window_onto_the_slides_gradient(string turn)
    {
        var slide = TestDeck.Parse(new TestSlide(TestDeck.Shape("")
            .Replace("<p:sp>", "<p:sp useBgFill=\"1\">")
            .Replace("<a:xfrm>", $"<a:xfrm {turn}>"))
        {
            Background = $"""<p:bg><p:bgPr>{Fill("""<a:path path="circle"><a:fillToRect l="20000" t="30000" r="80000" b="70000"/></a:path>""")}<a:effectLst/></p:bgPr></p:bg>"""
        })[0];

        var shape = (FloatingShapeElement) slide[1];
        var placed = (PlacedRadialGradient) GradientPlacement.Of(shape.Gradient!, shape, 0, 0, shape.WidthPoints, shape.HeightPoints);

        await Assert.That(placed.Centre.X).IsEqualTo(360).Within(0.01);
        await Assert.That(placed.Centre.Y).IsEqualTo(270).Within(0.01);
        await Assert.That(placed.Radius).IsEqualTo(450).Within(0.01);
        await Assert.That(placed.Focus.X).IsEqualTo(144).Within(0.01);
        await Assert.That(placed.Focus.Y).IsEqualTo(162).Within(0.01);
    }
}
