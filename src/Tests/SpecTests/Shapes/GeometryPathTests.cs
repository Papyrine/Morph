using SkiaSharp;
using static ShapeFiles;

/// <summary>
/// How the <c>a:path</c>s of a geometry of a shape's own are filled and stroked, as PowerPoint 16, Word 16 and
/// Excel 16 do it (2026-12-24), which agree.
/// </summary>
public class GeometryPathTests
{
    const string line = """<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:miter lim="800000"/></a:ln>""";
    const string blue = "4472C4";
    const string red = "FF0000";
    const string white = "FFFFFF";

    static string Path(string contours, string attributes = "") =>
        $"""<a:path w="200" h="100" {attributes}>{contours}</a:path>""";

    static string Box(int left, int top, int right, int bottom, bool closed = true) =>
        Contour(closed, (left, top), (right, top), (right, bottom), (left, bottom));

    // The same box, wound the other way
    static string BoxBack(int left, int top, int right, int bottom) =>
        Contour(true, (left, top), (left, bottom), (right, bottom), (right, top));

    const string star = """<a:moveTo><a:pt x="100" y="0"/></a:moveTo><a:lnTo><a:pt x="158" y="91"/></a:lnTo><a:lnTo><a:pt x="4" y="35"/></a:lnTo><a:lnTo><a:pt x="196" y="35"/></a:lnTo><a:lnTo><a:pt x="42" y="91"/></a:lnTo><a:close/>""";

    static string Colour(SKBitmap page, int x, int y)
    {
        var pixel = page.GetPixel(x, y);
        return pixel.Alpha == 0 ? white : $"{pixel.Red:X2}{pixel.Green:X2}{pixel.Blue:X2}";
    }

    // At 72 dpi a pixel is a point, so that a point of the path is where it is on the page
    static async Task IsDrawn(string properties, params (int X, int Y, string Colour)[] wanted)
    {
        foreach (var (painter, page) in ShapePainters.Draw(Parse(PowerPoint, properties), 72))
        {
            using (page)
            {
                foreach (var (x, y, colour) in wanted)
                {
                    await Assert.That(Colour(page, x, y)).IsEqualTo(colour).Because($"of {painter} at {x}, {y}");
                }
            }
        }
    }

    // A contour in another of its path is a hole whichever way it is wound: it was one only wound the other way
    [Test]
    public async Task A_contour_within_another_is_a_hole()
    {
        foreach (var inner in (string[]) [Box(50, 25, 150, 75), BoxBack(50, 25, 150, 75)])
        {
            await IsDrawn(
                Geometry(Path(Box(0, 0, 200, 100) + inner + Box(90, 40, 110, 60))) + Solid(blue),
                (25, 50, blue),
                (70, 50, white),
                (100, 50, blue));
        }
    }

    [Test]
    public async Task The_middle_of_a_star_is_empty_and_its_line_has_no_gaps() =>
        await IsDrawn(
            Geometry(Path(star)) + Solid(blue) + line,
            (100, 50, white),
            (100, 20, blue),
            // Where the line crosses itself
            (125, 35, red),
            (75, 35, red));

    // A shape in a line of text has painters of its own
    [Test]
    [Arguments(0)]
    [Arguments(180)]
    public async Task The_line_of_a_star_in_a_line_of_text_has_no_gaps(int turn)
    {
        var shape = Shape(PowerPoint, Geometry(Path(star)) + Solid(blue));
        var paragraph = new ParagraphElement
        {
            Runs =
            [
                new()
                {
                    Text = "",
                    Properties = new(),
                    InlineImageWidthPoints = 200,
                    InlineImageHeightPoints = 100,
                    InlineShapeGroup = new()
                    {
                        ChildExtentX = 200,
                        ChildExtentY = 100,
                        RotationDegrees = turn,
                        Shapes =
                        [
                            new()
                            {
                                X = 0,
                                Y = 0,
                                Width = 200,
                                Height = 100,
                                Geometry = GroupShapeGeometry.Rectangle,
                                Subpaths = shape.Subpaths,
                                FillColorHex = blue,
                                ColorHex = red,
                                LineWidthEmu = 38100
                            }
                        ]
                    }
                }
            ],
            Properties = new()
        };
        var document = new ParsedDocument
        {
            PageSettings = new()
            {
                WidthPoints = 300,
                HeightPoints = 300,
                MarginTop = 20,
                MarginBottom = 20,
                MarginLeft = 20,
                MarginRight = 20
            },
            Elements = [paragraph]
        };
        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            using (page)
            {
                await IsAt(100, 50, white);
                await IsAt(100, 20, blue);
                await IsAt(125, 35, red);
                await IsAt(75, 35, red);

                // The shape stands 20pt in and down the page
                async Task IsAt(int x, int y, string colour) =>
                    await Assert.That(turn == 0 ? Colour(page, 20 + x, 20 + y) : Colour(page, 219 - x, 119 - y)).IsEqualTo(colour).Because($"of {painter} at {x}, {y}");
            }
        }
    }

    [Test]
    [Arguments(Word)]
    [Arguments(PowerPoint)]
    [Arguments(Excel)]
    public async Task Each_path_is_filled_by_itself(string program)
    {
        var one = Shape(program, Geometry(Path(Box(0, 0, 200, 100) + Box(50, 25, 150, 75))) + Solid(blue)).Parts();
        var two = Shape(program, Geometry(Path(Box(0, 0, 200, 100)) + Path(Box(50, 25, 150, 75))) + Solid(blue)).Parts();

        await Assert.That(one.Select(_ => (_.Subpaths!.Count, _.EvenOdd))).IsEquivalentTo([(2, true)]);
        await Assert.That(two.Select(_ => (_.Subpaths!.Count, _.EvenOdd))).IsEquivalentTo([(1, true), (1, true)]);
    }

    // 4472C4 at half is A1B8E1 over white, and 7395D2 over itself
    [Test]
    public async Task Where_two_paths_meet_a_translucent_fill_is_painted_twice()
    {
        const string fill = """<a:solidFill><a:srgbClr val="4472C4"><a:alpha val="50000"/></a:srgbClr></a:solidFill>""";
        foreach (var (painter, page) in ShapePainters.Draw(Parse(PowerPoint, Geometry(Path(Box(0, 0, 130, 100)) + Path(Box(70, 0, 200, 100))) + fill), 72))
        {
            using (page)
            {
                var once = Over(page.GetPixel(30, 50));
                var twice = Over(page.GetPixel(100, 50));
                await Assert.That(once).IsEqualTo(161.5).Within(1.6).Because(painter);
                await Assert.That(twice).IsEqualTo(114.75).Within(1.6).Because(painter);
            }
        }

        // The red of a pixel once it is on white paper
        static double Over(SKColor pixel) =>
            pixel.Red * (pixel.Alpha / 255.0) + 255 - pixel.Alpha;
    }

    [Test]
    [Arguments("lighten", "8FAADC")]
    [Arguments("lightenLess", "698ED0")]
    [Arguments("norm", "4472C4")]
    [Arguments("darkenLess", "375C9E")]
    [Arguments("darken", "294476")]
    public async Task A_path_may_be_lighter_or_darker(string mode, string expected)
    {
        foreach (var program in (string[]) [Word, PowerPoint, Excel])
        {
            var shape = Shape(program, Geometry(Path(Box(0, 0, 200, 100), $"fill=\"{mode}\"")) + Solid(blue));
            await Assert.That(shape.Parts().Single().FillColorHex).IsEqualTo(expected);
        }
    }

    [Test]
    public async Task A_path_without_a_fill_is_only_stroked() =>
        await IsDrawn(
            Geometry(Path(Box(10, 10, 90, 90), "fill=\"none\"") + Path(Box(110, 10, 190, 90))) + Solid(blue) + line,
            (50, 50, white),
            (10, 50, red),
            (150, 50, blue),
            (110, 50, red));

    [Test]
    public async Task A_path_without_a_stroke_is_only_filled() =>
        await IsDrawn(
            Geometry(Path(Box(10, 10, 90, 90), "stroke=\"0\"") + Path(Box(110, 10, 190, 90))) + Solid(blue) + line,
            (50, 50, blue),
            (10, 50, blue),
            (110, 50, red));

    // The second path's fill lies over the first's, but not over its line
    [Test]
    public async Task Every_fill_is_painted_before_the_first_line() =>
        await IsDrawn(
            Geometry(Path(Box(10, 10, 120, 90)) + Path(Box(80, 20, 190, 80), "fill=\"darken\"")) + Solid(blue) + line,
            (120, 50, red),
            (110, 50, "294476"),
            (50, 50, blue));

    // It was closed by its line as well when another contour of the shape was
    [Test]
    public async Task An_open_contour_is_filled_to_its_end_and_stroked_without() =>
        await IsDrawn(
            Geometry(Path(Box(10, 10, 90, 90, closed: false) + Box(110, 10, 190, 90))) + Solid(blue) + line,
            (12, 50, blue),
            (10, 50, blue),
            (90, 50, red),
            (110, 50, red));

    // Office opens these files and shows nothing where the shape is; they were filled boxes
    [Test]
    [Arguments("")]
    [Arguments("""<a:path w="200" h="100"/>""")]
    [Arguments("""<a:path w="200" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo></a:path>""")]
    [Arguments("""<a:path w="200" h="100"><a:lnTo><a:pt x="200" y="0"/></a:lnTo><a:lnTo><a:pt x="200" y="100"/></a:lnTo><a:close/></a:path>""")]
    [Arguments("""<a:path w="200" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="200" y="0"/></a:lnTo><a:lnTo><a:pt x="200" y="100"/></a:lnTo><a:close/><a:lnTo><a:pt x="0" y="100"/></a:lnTo></a:path>""")]
    public async Task A_geometry_with_nothing_to_draw_draws_nothing(string paths)
    {
        foreach (var program in (string[]) [Word, PowerPoint, Excel])
        {
            var shapes = Parse(program, Geometry(paths) + Solid(blue) + line).Elements.OfType<FloatingShapeElement>();
            await Assert.That(shapes.SelectMany(_ => _.Parts())).IsEmpty().Because(program);
        }
    }

    // A connector drawn by hand bends where its geometry does, whether or not it says it has no fill
    [Test]
    [Arguments("")]
    [Arguments("fill=\"none\"")]
    public async Task A_connector_follows_its_own_geometry(string attributes)
    {
        var geometry = Geometry(Path(Contour(false, (0, 0), (100, 0), (100, 100), (200, 100)), attributes));
        var connector = TestDeck.Parse(
            $"""
             <p:cxnSp><p:nvCxnSpPr><p:cNvPr id="2" name=""/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
             <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{geometry}{line}</p:spPr></p:cxnSp>
             """).OfType<FloatingShapeElement>().Single();

        await Assert.That(connector.Subpaths!.Single()).IsEquivalentTo([(0d, 0d), (0.5, 0), (0.5, 1), (1, 1)]);
    }

    [Test]
    public async Task The_svg_painter_and_the_html_draw_the_paths()
    {
        var document = Parse(PowerPoint, Geometry(Path(Box(0, 0, 200, 100) + Box(50, 25, 150, 75)) + Path(Box(90, 40, 110, 60), "fill=\"darken\" stroke=\"0\"")) + Solid(blue) + line);
        foreach (var markup in (string[]) [ShapePainters.Svg(document), HtmlExporter.Export(document)])
        {
            await Assert.That(markup.Split("fill-rule=\"evenodd\"").Length - 1).IsEqualTo(2);
            await Assert.That(markup).Contains("294476");
            // One line, round the first path alone
            await Assert.That(Regex.Count(markup, "stroke=\"#ff0000\"", RegexOptions.IgnoreCase)).IsEqualTo(1);
        }
    }

    // A picture's cut has no rule of its own, so the contours are wound to say which are holes
    [Test]
    public async Task A_picture_shows_what_is_behind_a_hole()
    {
        var geometry = Geometry(Path(Box(0, 0, 200, 100) + Box(50, 25, 150, 75)));
        var slide = new TestSlide(
            $"""
             <p:pic><p:nvPicPr><p:cNvPr id="2" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
             <p:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
             <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{geometry}</p:spPr></p:pic>
             """)
        {
            Picture = BluePicture()
        };
        using var stream = TestDeck.Build(slide);
        var document = PowerPointConverter.Parse(stream, null);
        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            using (page)
            {
                await Assert.That(Colour(page, 25, 50)).IsEqualTo("0000FF").Because(painter);
                await Assert.That(Colour(page, 100, 50)).IsEqualTo(white).Because(painter);
            }
        }

        // Round the outside, back to its beginning, then in to the hole, round it the other way and out again
        await Assert.That(HtmlExporter.Export(document))
            .Contains("clip-path: polygon(0% 0%, 100% 0%, 100% 100%, 0% 100%, 0% 0%, 0% 0%, 25% 75%, 75% 75%, 75% 25%, 25% 25%, 25% 75%, 0% 0%)");
    }

    static byte[] BluePicture()
    {
        using var bitmap = new SKBitmap(4, 4);
        bitmap.Erase(SKColors.Blue);
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    // A group cuts what reaches past its frame: each path by itself, and a line where it leaves it
    [Test]
    public async Task A_groups_frame_cuts_each_layer()
    {
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? outline = [[(0, 0), (1, 0), (1, 1), (0, 1)]];
        var before = outline;
        IReadOnlyList<ShapeLayer>? layers =
        [
            new([[(0, 0), (1, 0), (1, 1), (0, 1)]], Filled: true, Stroked: false, Shade: -0.4, EvenOdd: true),
            new([[(0.75, 0), (1, 0), (1, 1)]], Filled: true, Stroked: false),
            new([[(0, 0.5), (1, 0.5), (1, 0.75), (0, 0.75)]], Filled: false, Stroked: true, Open: true)
        ];
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? fillOutline = null;

        // A box of 200 by 100, of which the frame shows the left half
        await Assert.That(GroupFrameClipper.TryClip(ref outline, ref layers, ref fillOutline, (50, 50, 200, 100), (0, 0, 150, 300))).IsTrue();
        await Assert.That(fillOutline).IsSameReferenceAs(before);
        await Assert.That(outline!.Single().Max(_ => _.X)).IsEqualTo(0.5);
        await Assert.That(layers!.Count).IsEqualTo(2);
        await Assert.That(layers[0]).Satisfies(_ => _ is {EvenOdd: true, Shade: -0.4, Filled: true, Stroked: false});
        await Assert.That(layers[0].Subpaths.Single().Max(_ => _.X)).IsEqualTo(0.5);
        await Assert.That(layers[1]).Satisfies(_ => _ is {Open: true, Stroked: true, Filled: false});
        await Assert.That(layers[1].Subpaths.Count).IsEqualTo(2);
        await Assert.That(layers[1].Subpaths[0]).IsEquivalentTo([(0d, 0.5), (0.5, 0.5)]);
        await Assert.That(layers[1].Subpaths[1]).IsEquivalentTo([(0.5, 0.75), (0d, 0.75)]);

        // Nothing of it is in a frame that ends before it begins
        outline = before;
        layers = null;
        await Assert.That(GroupFrameClipper.TryClip(ref outline, ref layers, ref fillOutline, (50, 50, 200, 100), (0, 0, 40, 300))).IsFalse();
    }
}
