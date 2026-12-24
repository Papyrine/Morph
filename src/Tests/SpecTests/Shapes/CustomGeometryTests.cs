using static ShapeFiles;
using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Shapes with a geometry of their own (<c>a:custGeom</c>), as PowerPoint 16, Word 16 and Excel 16 draw them
/// (2026-12-24): the three agree but where a test says otherwise.
/// </summary>
public class CustomGeometryTests
{
    // A curve was twelve chords in Word and Excel however long: a page-wide wave drew as facets
    [Test]
    [Arguments(Word)]
    [Arguments(PowerPoint)]
    [Arguments(Excel)]
    public async Task A_curve_is_cut_by_its_length(string program)
    {
        const string wave = """<a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:cubicBezTo><a:pt x="0" y="0"/><a:pt x="200" y="0"/><a:pt x="200" y="100"/></a:cubicBezTo><a:close/>""";
        var shape = Shape(program, Geometry($"""<a:path w="200" h="100">{wave}</a:path>""") + Solid("4472C4"));

        var contour = shape.Subpaths!.Single();
        var longest = contour.Zip(contour.Skip(1), (from, to) => Math.Sqrt(Math.Pow(200 * (to.X - from.X), 2) + Math.Pow(100 * (to.Y - from.Y), 2))).Max();

        await Assert.That(longest).IsLessThan(6);
        // The middle of the curve, three quarters of the way up its handles
        await Assert.That(contour.Min(_ => _.Y)).IsEqualTo(0.25).Within(0.001);
    }

    static string Arc(string radiusX, string radiusY, string start, string swing) =>
        $"""<a:arcTo wR="{radiusX}" hR="{radiusY}" stAng="{start}" swAng="{swing}"/>""";

    static string Move(string x, string y) =>
        $"""<a:moveTo><a:pt x="{x}" y="{y}"/></a:moveTo>""";

    // In points, for a shape of 200 by 100 of them
    static List<(double X, double Y)> Points(FloatingShapeElement shape) =>
        [.. shape.Subpaths!.Single().Select(_ => (200 * _.X, 100 * _.Y))];

    static async Task IsAt((double X, double Y) point, double x, double y)
    {
        await Assert.That(point.X).IsEqualTo(x).Within(0.02);
        await Assert.That(point.Y).IsEqualTo(y).Within(0.02);
    }

    // A geometry with an arc in it was its bounding rectangle
    [Test]
    [Arguments(Word)]
    [Arguments(PowerPoint)]
    [Arguments(Excel)]
    public async Task An_arc_runs_round_its_ellipse(string program)
    {
        var path = $"""<a:path w="200" h="100">{Move("0", "100")}{Arc("100", "100", "10800000", "5400000")}<a:close/></a:path>""";
        var points = Points(Shape(program, Geometry(path) + Solid("4472C4")));

        await IsAt(points[0], 0, 100);
        await IsAt(points[^1], 100, 0);
        foreach (var (x, y) in points)
        {
            await Assert.That(Math.Sqrt((x - 100) * (x - 100) + (y - 100) * (y - 100))).IsEqualTo(100).Within(0.001);
        }
    }

    // Where the arc goes from (100, 50), and how far it reaches. An angle is the direction a point of the ellipse is seen in.
    [Test]
    // From 45 degrees to 135, about a centre 26.83 each way from both ends
    [Arguments("60", "30", "2700000", "5400000", 46.34, 50, 46.34, 50, 100, 53.17)]
    // Back round
    [Arguments("50", "50", "10800000", "-10800000", 200, 50, 100, 50, 200, 100)]
    // Office stops where it has been once round
    [Arguments("40", "25", "10800000", "27000000", 100, 50, 100, 25, 180, 75)]
    [Arguments("40", "25", "10800000", "43200000", 100, 50, 100, 25, 180, 75)]
    // A start more than once round, and one before its beginning
    [Arguments("50", "50", "32400000", "5400000", 150, 0, 100, 0, 150, 50)]
    [Arguments("50", "50", "-10800000", "5400000", 150, 0, 100, 0, 150, 50)]
    // No width, and no height
    [Arguments("0", "40", "10800000", "5400000", 100, 10, 100, 10, 100, 50)]
    [Arguments("40", "0", "10800000", "5400000", 140, 50, 100, 50, 140, 50)]
    // The ellipse turned about: three quarters round it
    [Arguments("-40", "40", "0", "5400000", 140, 10, 100, 10, 180, 90)]
    public async Task An_arc_ends_and_reaches_where_office_draws_it(string radiusX, string radiusY, string start, string swing, double endX, double endY, double left, double top, double right, double bottom)
    {
        var path = $"""<a:path w="200" h="100">{Move("100", "50")}{Arc(radiusX, radiusY, start, swing)}</a:path>""";
        var points = Points(Shape(PowerPoint, Geometry(path) + Solid("4472C4") + $"""<a:ln w="12700">{Solid("000000")}</a:ln>"""));

        await IsAt(points[^1], endX, endY);
        await IsAt((points.Min(_ => _.X), points.Min(_ => _.Y)), left, top);
        await IsAt((points.Max(_ => _.X), points.Max(_ => _.Y)), right, bottom);
    }

    // The length of a bar as long as each guide, read off PowerPoint's and Word's drawing of a shape 150pt by 100pt
    [Test]
    [Arguments("w", 1905000)]
    [Arguments("h", 1270000)]
    [Arguments("r", 1905000)]
    [Arguments("b", 1270000)]
    [Arguments("l", 0)]
    [Arguments("t", 0)]
    [Arguments("hc", 952500)]
    [Arguments("vc", 635000)]
    [Arguments("ss", 1270000)]
    [Arguments("ls", 1905000)]
    [Arguments("wd2", 952500)]
    [Arguments("wd3", 635000)]
    [Arguments("wd4", 476250)]
    [Arguments("wd5", 381000)]
    [Arguments("wd6", 317500)]
    [Arguments("wd8", 238125)]
    [Arguments("wd10", 190500)]
    [Arguments("wd12", 158750)]
    [Arguments("wd32", 59531.25)]
    [Arguments("hd2", 635000)]
    [Arguments("hd3", 423333.33)]
    [Arguments("hd4", 317500)]
    [Arguments("hd5", 254000)]
    [Arguments("hd6", 211666.67)]
    [Arguments("hd8", 158750)]
    [Arguments("hd10", 127000)]
    [Arguments("hd12", 105833.33)]
    [Arguments("hd32", 39687.5)]
    [Arguments("ssd2", 635000)]
    [Arguments("ssd4", 317500)]
    [Arguments("ssd6", 211666.67)]
    [Arguments("ssd8", 158750)]
    [Arguments("ssd16", 79375)]
    [Arguments("ssd32", 39687.5)]
    [Arguments("cd2", 10800000)]
    [Arguments("cd4", 5400000)]
    [Arguments("cd8", 2700000)]
    [Arguments("3cd4", 16200000)]
    [Arguments("3cd8", 8100000)]
    [Arguments("5cd8", 13500000)]
    [Arguments("7cd8", 18900000)]
    [Arguments("nothing", null)]
    public async Task A_name_is_the_length_office_gives_it(string name, double? expected)
    {
        var found = new ShapeGuides(1905000, 1270000).TryRead(name, out var value);

        await Assert.That(found).IsEqualTo(expected != null);
        await Assert.That(value).IsEqualTo(expected ?? 0).Within(0.01);
    }

    // As above. Guides are apart by a semicolon, and x is the one drawn.
    [Test]
    [Arguments("x=*/ w 1 3", 635000)]
    [Arguments("x=+- w 100000 500000", 1505000)]
    [Arguments("x=+/ w h 3", 1058333.33)]
    [Arguments("x=?: 1 400000 800000", 400000)]
    [Arguments("x=?: 0 400000 800000", 800000)]
    [Arguments("x=?: -1 400000 800000", 800000)]
    [Arguments("x=abs -700000", 700000)]
    [Arguments("x=at2 1000 1000", 2700000)]
    [Arguments("x=at2 2000 1000", 1593903.07)]
    [Arguments("x=at2 -1000 1000", 8100000)]
    [Arguments("x=cat2 1000000 3000 4000", 600000)]
    [Arguments("x=sat2 1000000 3000 4000", 800000)]
    [Arguments("x=cos 1000000 3600000", 500000)]
    [Arguments("x=sin 1000000 1800000", 500000)]
    [Arguments("x=tan 1000000 2700000", 1000000)]
    [Arguments("x=max 300000 900000", 900000)]
    [Arguments("x=min 300000 900000", 300000)]
    [Arguments("x=mod 300000 400000 1200000", 1300000)]
    [Arguments("x=pin 300000 100000 900000", 300000)]
    [Arguments("x=pin 300000 1000000 900000", 900000)]
    [Arguments("x=pin 300000 500000 900000", 500000)]
    [Arguments("x=pin 900000 500000 300000", 900000)]
    [Arguments("x=pin 900000 1200000 300000", 300000)]
    [Arguments("x=sqrt 810000000000", 900000)]
    [Arguments("x=val 650000", 650000)]
    // Not whole numbers, on the way
    [Arguments("a=*/ 1 1 3;x=*/ a 1500000 1", 500000)]
    // Nothing is divided by nothing
    [Arguments("x=*/ 500000 1 0", 500000)]
    [Arguments("x=+/ 400000 100000 0", 500000)]
    [Arguments("x=sqrt -100", 0)]
    // A name is what it was last said to be, one of Office's own too
    [Arguments("a=val 300000;a=val 800000;x=+- a 0 0", 800000)]
    [Arguments("a=val 300000;x=+- a 0 0;a=val 800000", 300000)]
    [Arguments("w=val 300000;x=val w", 300000)]
    [Arguments("x=  */   w  1  3 ", 635000)]
    [Arguments("a=*/ 2000000000 2000000000 1;b=*/ a 1 2000000000;x=*/ b 1 4000", 500000)]
    // What Office will not open the file for
    [Arguments("x=+- x 1 0", 1)]
    [Arguments("x=+- later 1 0;later=val 5", 1)]
    [Arguments("x=nonsense 5", 0)]
    [Arguments("x=*/ 5", 0)]
    [Arguments("x=", 0)]
    public async Task A_guide_is_worked_out_as_office_does(string formulas, double expected)
    {
        var markup = string.Concat(formulas.Split(';').Select(_ => _.Split('=', 2)).Select(_ => $"""<a:gd name="{_[0]}" fmla="{_[1]}"/>"""));
        var guides = new ShapeGuides(1905000, 1270000);
        guides.Read(new A.ShapeGuideList($"""<a:gdLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{markup}</a:gdLst>"""));

        await Assert.That(guides.TryRead("x", out var value)).IsTrue();
        await Assert.That(value).IsEqualTo(expected).Within(0.02);
    }

    // A path without a size of its own is in the shape's, 2540000 by 1270000
    [Test]
    [Arguments(Word)]
    [Arguments(PowerPoint)]
    [Arguments(Excel)]
    public async Task A_point_is_where_its_guides_put_it(string program)
    {
        var geometry = Geometry(
            $"""<a:path>{Move("l", "vc")}<a:lnTo><a:pt x="x" y="t"/></a:lnTo><a:lnTo><a:pt x="635000" y="b"/></a:lnTo><a:close/></a:path>""",
            """<a:gd name="x" fmla="*/ w adj 100000"/>""",
            adjustments: """<a:gd name="adj" fmla="val 75000"/>""");
        var points = Points(Shape(program, geometry + Solid("4472C4")));

        await IsAt(points[0], 0, 50);
        await IsAt(points[1], 150, 0);
        await IsAt(points[2], 50, 100);
    }

    // Office works a shape out at the size its group draws it, not at the one it was made at
    [Test]
    public async Task A_length_stays_as_it_is_in_a_stretched_group()
    {
        var geometry = Geometry($"""<a:path>{Contour(true, (0, 0), (635000, 0), (635000, 635000))}</a:path>""");
        var slide = TestDeck.Parse(
            $"""
             <p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
             <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/></a:xfrm></p:grpSpPr>
             <p:sp><p:nvSpPr><p:cNvPr id="4" name=""/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
             <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></a:xfrm>{geometry}{Solid("4472C4")}</p:spPr></p:sp></p:grpSp>
             """);

        await IsAt(Points(slide.OfType<FloatingShapeElement>().Single())[1], 50, 0);
    }

    // The rectangle is in the shape's own units, whatever its paths are in, and may reach outside it
    [Test]
    [Arguments(Word)]
    [Arguments(PowerPoint)]
    [Arguments(Excel)]
    public async Task Text_stands_in_the_geometrys_rectangle(string program)
    {
        const string path = """<a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:close/></a:path>""";

        var box = Box("""l="wd10" t="a" r="1905000" b="1397000" """);
        await Assert.That(box.Insets.Left).IsEqualTo(20).Within(1e-6);
        await Assert.That(box.Insets.Right).IsEqualTo(50).Within(1e-6);
        // Excel's rows print a little taller than they are said to be, and the shape with them
        await Assert.That(box.Insets.Top).IsEqualTo(box.HeightPoints * 0.3).Within(1e-6);
        await Assert.That(box.Insets.Bottom).IsEqualTo(box.HeightPoints - 110).Within(1e-6);

        await Assert.That(Box("""l="l" t="t" r="r" b="b" """).Insets).IsEqualTo(default(WordArtInsets));
        // Office draws nothing to read in one without a size
        await Assert.That(Box("""l="0" t="0" r="0" b="0" """).Insets).IsEqualTo(default(WordArtInsets));

        FloatingTextBoxElement Box(string rectangle) =>
            TextBox(program, Geometry(path, """<a:gd name="a" fmla="*/ h 3 10"/>""", rectangle));
    }

    // Two inches are one on a sheet printed at half its size, the lengths of a geometry with the rest
    [Test]
    public async Task A_sheet_printed_smaller_shrinks_its_geometries()
    {
        var geometry = Geometry($"""<a:path>{Contour(true, (0, 0), (635000, 0), (635000, 635000))}</a:path>""", rectangle: """l="635000" t="0" r="r" b="b" """);
        var box = SheetTextBox(geometry, 50);

        await Assert.That(box.WidthPoints).IsEqualTo(100).Within(0.01);
        await Assert.That(box.Subpaths!.Single()[1].X).IsEqualTo(0.25).Within(0.001);
        await Assert.That(box.Insets.Left).IsEqualTo(25).Within(0.01);
    }

    // A Word group's child with an arc in it was not drawn at all
    [Test]
    public async Task A_shape_of_a_word_group_may_have_an_arc()
    {
        var path = $"""<a:path w="200" h="100">{Move("0", "100")}{Arc("100", "100", "10800000", "5400000")}<a:close/></a:path>""";
        await IsAt(Points(WordGroupShape(Geometry(path) + Solid("4472C4")))[^1], 100, 0);
    }

    // Numbers no shape has, from a file that means harm or was damaged
    [Test]
    public async Task A_geometry_of_wild_numbers_stays_within_bounds()
    {
        var guides = string.Concat(Enumerable.Range(1, 200).Select(_ => $"""<a:gd name="g{_}" fmla="*/ g{_ - 1} g{_ - 1} 1"/>"""));
        var path =
            $"""
             <a:path w="1" h="1">{Move("-9223372036854775808", "9223372036854775807")}<a:lnTo><a:pt x="g200" y="g200"/></a:lnTo>
             {Arc("g200", "9223372036854775807", "9223372036854775807", "-9223372036854775808")}{Arc("1", "g200", "g200", "g200")}
             <a:cubicBezTo><a:pt x="g200" y="0"/><a:pt x="0" y="g200"/><a:pt x="99999999999999999999999999" y="0"/></a:cubicBezTo>
             <a:lnTo><a:pt x="unknown" y="0"/></a:lnTo><a:lnTo/><a:quadBezTo><a:pt x="0" y="0"/></a:quadBezTo><a:arcTo wR="1" hR="1" stAng="0" swAng="x"/></a:path>
             """;
        var points = Points(Shape(PowerPoint, Geometry(path, """<a:gd name="g0" fmla="val 9223372036854775807"/>""" + guides) + Solid("4472C4")));

        await Assert.That(points.Count).IsLessThan(2000);
        await Assert.That(points.All(_ => Math.Abs(_.X) <= 100_001 && Math.Abs(_.Y) <= 100_001)).IsTrue();
    }
}
