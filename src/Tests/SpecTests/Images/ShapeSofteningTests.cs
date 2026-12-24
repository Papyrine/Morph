/// <summary>
/// Soft edges (<c>a:softEdge</c>) and blur (<c>a:blur</c>) of a shape: Word 16 and PowerPoint 16 soften its
/// fill and its line together, as one drawing, and leave its text sharp (2026-12-24). The two are drawn as a
/// picture's are (<see cref="PictureSofteningTests"/>).
/// </summary>
public class ShapeSofteningTests
{
    const string red = """<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>""";
    const string half = """<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>""";
    const string none = "<a:noFill/>";
    const string softEdge = """<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""";

    static string Line(double points) =>
        string.Create(CultureInfo.InvariantCulture, $"""<a:ln w="{points * 12700}"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:miter lim="800000"/></a:ln>""");

    static string Soft(int points) =>
        $"""<a:effectLst><a:softEdge rad="{points * 12700}"/></a:effectLst>""";

    static string Gradient(int turns) =>
        $"""<a:gradFill rotWithShape="{turns}"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>""";

    // What PowerPoint 16 draws of a shape of 240 by 180 points, exported at 192 dpi, a point of the slide
    // each: where in the shape's upright box, and the colour there.
    static IEnumerable<(string Name, string Properties, string Geometry, int Turn, (int X, int Y, string Color)[] Points)> Shapes() =>
    [
        ("a colour", red + Soft(12), "rect", 0, [(6, 90, "FFE2E2"), (9, 90, "FFAEAE"), (11, 90, "FF7B7B"), (13, 90, "FF4D4D"), (18, 90, "FF0909"), (60, 90, "FF0000")]),
        // The line's outer edge is where the fade starts, and its inner one stays sharp
        ("a line round it", red + Line(12) + Soft(12), "rect", 0, [(-4, 90, "FBFBFF"), (0, 90, "E2E2FF"), (3, 90, "AEAEFF"), (5, 90, "7B7BFF"), (8, 90, "FF3636"), (12, 90, "FF0909"), (60, 90, "FF0000")]),
        ("a line alone", none + Line(24) + Soft(6), "rect", 0, [(-9, 90, "E7E7FF"), (-6, 90, "6C6CFF"), (0, 90, "0000FF"), (5, 90, "4242FF"), (8, 90, "CCCCFF"), (60, 90, "FFFFFF")]),
        ("a blur", red + Line(12) + """<a:effectLst><a:blur rad="152400"/></a:effectLst>""", "rect", 0, [(-12, 90, "EEEEFF"), (-6, 90, "7F7FFE"), (0, 90, "2312EE"), (6, 90, "800080"), (12, 90, "EE0012"), (60, 90, "FF0000")]),
        ("an ellipse", red + Soft(48), "ellipse", 0, [(30, 90, "FFE0E0"), (42, 90, "FFADAD"), (54, 90, "FF6868"), (66, 90, "FF3030"), (120, 90, "FF0101"), (120, 42, "FF9C9C")]),
        ("a half clear one", half + Line(12) + Soft(12), "rect", 0, [(0, 90, "E2E2FF"), (4, 90, "9797FF"), (12, 90, "FF8484"), (60, 90, "FF7F7F")]),
        ("a can", red + Line(6) + Soft(12), "can", 0, [(120, 22, "FF6666"), (120, 45, "0000FF"), (120, 90, "FF0000"), (120, 165, "FF0E0E")]),
        // Turned, the corners stand outside the upright box
        ("a turned gradient", Gradient(1) + Soft(12), "rect", 30, [(73, -20, "FB0A3F"), (167, 200, "3F0AFB"), (66, -36, "FFECEF"), (58, -42, "FFFFFF"), (120, 90, "BA00BA"), (40, 40, "FB0039"), (200, 140, "3900FB"), (60, 60, "F2005F")]),
        ("a gradient that does not turn", Gradient(0) + Soft(12), "rect", 30, [(120, 90, "BA00BA"), (40, 40, "F00062"), (200, 140, "6200F0"), (60, 60, "E6007A")]),
        ("a turned arrow", red + Line(6) + Soft(12), "rightArrow", 30, [(120, 90, "FF0000"), (60, 60, "FF0000"), (120, 40, "F2F2FF"), (200, 130, "FF0101")])
    ];

    [Test]
    public async Task Every_painter_draws_them_as_PowerPoint_does()
    {
        foreach (var (name, properties, geometry, turn, points) in Shapes())
        {
            // Half a point in, so a pixel stands about each point; a slide on the page these are drawn on
            // begins 20 points down.
            var document = PicturePainters.Document([.. PictureFiles.SlideShape(PictureFiles.Box(30.5, 40.5, 240, 180, geometry, turn), properties)]);
            foreach (var (painter, page) in PicturePainters.Draw(document, 144))
            {
                foreach (var (x, y, color) in points)
                {
                    // Office cuts back by whole pixels, and PDFium draws a picture out to whole ones
                    await AssertColor(At(page, 30 + x, 60 + y), Color.ParseHex(color).ToPixel<Rgba32>(), 20, $"{name} at {x}, {y} by {painter}");
                }
            }
        }
    }

    // The mean over the point of the page there, of a page of two pixels to the point
    static Rgba32 At(Image<Rgba32> page, int x, int y)
    {
        var pixels = new[] {page[2 * x, 2 * y], page[2 * x + 1, 2 * y], page[2 * x, 2 * y + 1], page[2 * x + 1, 2 * y + 1]};
        return new((byte) pixels.Average(_ => _.R), (byte) pixels.Average(_ => _.G), (byte) pixels.Average(_ => _.B));
    }

    // A 100 by 60pt shape in red with a line of 6 points in blue and soft edges of 12, where it is drawn on a
    // page of 300, and whether it holds a letter.
    static (ParsedDocument Document, int X, int Y) Carried(string carrier)
    {
        var properties = red + Line(6) + softEdge;
        var picture = PicturePainters.Png(20, 12, (_, _) => new(255, 0, 0));
        return carrier switch
        {
            "Word shape" => (PictureFiles.Shape(properties), 50, 50),
            "Word shape behind the text" => (PictureFiles.Shape(properties, behind: true), 50, 50),
            "Word shape of a group" => (PictureFiles.ShapeInGroup(properties), 50, 50),
            "Word shape of a group behind the text" => (PictureFiles.ShapeInGroup(properties, behind: true), 50, 50),
            "Word text box" => (PictureFiles.Shape(properties, "E"), 50, 50),
            "Word text box of a group" => (PictureFiles.ShapeInGroup(properties, "E"), 50, 50),
            "Word shape in the line" => (PictureFiles.ShapeInline(properties), 20, 20),
            "Word shape of a group in the line" => (PictureFiles.ShapeInInlineGroup(properties), 20, 20),
            "Word text box in the line" => (PictureFiles.ShapeInline(properties, "E"), 20, 20),
            "Word text box of a group in the line" => (PictureFiles.ShapeInInlineGroup(properties, "E"), 20, 20),
            "Word picture fill in the line" => (PictureFiles.FilledInline(picture, properties: Line(6) + softEdge), 20, 20),
            "Word picture fill of a group in the line" => (PictureFiles.FilledInInlineGroup(picture, properties: Line(6) + softEdge), 20, 20),
            "Word picture fill" => (PictureFiles.Filled(picture, properties: Line(6) + softEdge), 50, 50),
            "Word picture fill with text" => (PictureFiles.Filled(picture, properties: Line(6) + softEdge, text: "E"), 50, 50),
            "slide's shape" => Slide(PictureFiles.SlideShape(PictureFiles.Frame, properties)),
            "slide's text box" => Slide(PictureFiles.SlideShape(PictureFiles.Frame, properties, "E")),
            "slide's placeholder" => Slide(PictureFiles.SlidePlaceholder(PictureFiles.Frame, properties)),
            "slide's picture fill" => Slide(PictureFiles.SlideFilled(picture, properties: Line(6) + softEdge)),
            "slide's tiles" => Slide(PictureFiles.SlideFilled(picture, properties: Line(6) + softEdge, fill: """<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>""")),
            "slide's SmartArt" => Slide(PictureFiles.SlideDiagram(PictureFiles.Frame, properties)),
            "slide's SmartArt with text" => Slide(PictureFiles.SlideDiagram(PictureFiles.Frame, properties, "E")),
            "sheet's shape" => Sheet(PictureFiles.SheetShape([], properties)),
            "sheet's text box" => Sheet(PictureFiles.SheetShape([], properties, "E")),
            "sheet's picture fill" => Sheet(PictureFiles.SheetShape(picture, PictureFiles.Fill() + Line(6) + softEdge)),
            "sheet's picture fill with text" => Sheet(PictureFiles.SheetShape(picture, PictureFiles.Fill() + Line(6) + softEdge, "E")),
            _ => throw new ArgumentOutOfRangeException(nameof(carrier), carrier, null)
        };

        static (ParsedDocument Document, int X, int Y) Slide(List<DocumentElement> elements) =>
            (PicturePainters.Document([.. elements]), 50, 70);

        static (ParsedDocument Document, int X, int Y) Sheet(List<DocumentElement> elements) =>
            (PicturePainters.Document([.. elements]), 70, 70);
    }

    public static IEnumerable<string> Carriers() =>
    [
        "Word shape", "Word shape behind the text", "Word shape of a group", "Word shape of a group behind the text", "Word text box",
        "Word text box of a group", "Word shape in the line", "Word shape of a group in the line", "Word text box in the line",
        "Word text box of a group in the line", "Word picture fill in the line", "Word picture fill of a group in the line", "Word picture fill",
        "Word picture fill with text", "slide's shape", "slide's text box", "slide's placeholder", "slide's picture fill", "slide's tiles", "slide's SmartArt", "slide's SmartArt with text", "sheet's shape", "sheet's text box",
        "sheet's picture fill", "sheet's picture fill with text"
    ];

    [Test]
    [MethodDataSource(nameof(Carriers))]
    public async Task It_is_drawn_wherever_the_shape_stands(string carrier)
    {
        var (document, x, y) = Carried(carrier);
        foreach (var (painter, page) in PicturePainters.Draw(document, 144))
        {
            // The line's outer edge is 3 points outside the box, and the fade is half way 11 points in from it
            await AssertColor(At(page, x - 5, y + 30), new(255, 255, 255), 2, $"{carrier} by {painter}");
            await AssertColor(At(page, x, y + 30), new(245, 245, 255), 8, $"{carrier} by {painter}");
            await AssertColor(At(page, x + 6, y + 30), new(255, 162, 162), 20, $"{carrier} by {painter}");
            await AssertColor(At(page, x + 25, y + 30), new(255, 0, 0), 2, $"{carrier} by {painter}");
            await AssertColor(At(page, x + 25, y), new(245, 245, 255), 8, $"{carrier} by {painter}");
            await AssertColor(At(page, x + 99, y + 30), new(245, 245, 255), 8, $"{carrier} by {painter}");

            // The text stands over it as it is
            await Assert.That(Darkest(page, 2 * x + 80, 2 * y + 40, 40, 40) < 60).IsEqualTo(HasText(carrier)).Because($"{carrier} by {painter}");
        }
    }

    [Test]
    [MethodDataSource(nameof(Carriers))]
    public async Task The_html_has_it_softened(string carrier)
    {
        var (document, _, _) = Carried(carrier);
        using var picture = PicturePainters.Html(document).Single();

        // The box is 208 by 125 of its pixels, and the line and what the turn of its corners takes round it
        var (left, top) = ((picture.Width - 208) / 2, (picture.Height - 125) / 2);
        await Assert.That(left).IsBetween(6, 14);
        await Assert.That(top).IsBetween(6, 14);
        await Assert.That((int) picture[left - 5, top + 62].A).IsLessThan(10);
        await Assert.That((int) picture[left + 13, top + 62].A).IsEqualTo(93).Within(16);
        await AssertColor(picture[left + 52, top + 62], new(255, 0, 0), 2, carrier);

        // Its text is the page's own and not in the picture
        await Assert.That(Darkest(picture, left + 80, top + 40, 45, 45)).IsEqualTo(255);
        await Assert.That(HtmlExporter.Export(document, new() {EmitDocument = false}).Contains(">E<")).IsEqualTo(HasText(carrier));
    }

    static bool HasText(string carrier) =>
        carrier.Contains("text box") || carrier.Contains("with text") || carrier.Contains("placeholder");

    // The least of the strongest channel of any pixel there, which is 0 in black text and 255 on red or white
    static int Darkest(Image<Rgba32> page, int left, int top, int width, int height)
    {
        var darkest = 255;
        for (var y = top; y < top + height; y++)
        {
            for (var x = left; x < left + width; x++)
            {
                darkest = Math.Min(darkest, Math.Max(page[x, y].R, Math.Max(page[x, y].G, page[x, y].B)));
            }
        }

        return darkest;
    }

    // Its line lies round the cut, 6 points out of it, and fades with it.
    [Test]
    public async Task A_picture_cut_to_an_outline_is_softened_with_its_line()
    {
        var picture = PicturePainters.Png(20, 12, (_, _) => new(255, 0, 0));
        var document = PicturePainters.Document(new FloatingImageElement
        {
            ImageData = picture,
            ContentType = "image/png",
            WidthPoints = 160,
            HeightPoints = 160,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = 60,
            VerticalPositionPoints = 60,
            ClipToEllipse = true,
            Outline = new(6, "0000FF", 1),
            Softening = new(12)
        });
        foreach (var (painter, page) in PicturePainters.Draw(document, 144))
        {
            await AssertColor(At(page, 53, 140), new(255, 255, 255), 2, painter);
            await AssertColor(At(page, 59, 140), new(230, 230, 255), 8, painter);
            await AssertColor(At(page, 63, 140), new(255, 162, 162), 14, painter);
            await AssertColor(At(page, 90, 140), new(255, 0, 0), 2, painter);
        }
    }

    // A slide's shape is one with its picture and its line then, which draws no SVG.
    [Test]
    public async Task A_soft_shape_filled_with_an_svg_is_drawn_from_the_picture_beside_it()
    {
        var picture = PicturePainters.Png(20, 12, (_, _) => new(255, 0, 0));
        const string svg = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 12"><rect width="20" height="12" fill="#FF0000"/></svg>""";
        const string beside = """<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/></a:ext></a:extLst>""";
        var shape = PictureFiles.SlideFilled(picture, beside, Line(6) + softEdge, svg: Encoding.UTF8.GetBytes(svg)).OfType<FloatingShapeElement>().Single();
        await Assert.That(shape.ImageData!.SequenceEqual(picture)).IsTrue();
        await Assert.That(shape.ImageContentType).IsEqualTo("image/png");
    }

    [Test]
    public async Task The_line_of_a_soft_slide_shape_filled_with_a_picture_keeps_its_dashes()
    {
        var picture = PicturePainters.Png(20, 12, (_, _) => new(255, 0, 0));
        var dashed = Line(6).Replace("<a:miter", """<a:prstDash val="dash"/><a:miter""").Replace("<a:ln ", """<a:ln cap="rnd" """);
        foreach (var fill in new[] {"<a:stretch><a:fillRect/></a:stretch>", """<a:tile sx="100000" sy="100000" flip="none" algn="tl"/>"""})
        {
            var soft = PictureFiles.SlideFilled(picture, properties: dashed + softEdge, fill: fill).OfType<FloatingShapeElement>().Single();
            var sharp = PictureFiles.SlideFilled(picture, properties: dashed, fill: fill).OfType<FloatingShapeElement>().Last();
            await Assert.That((soft.LineColorHex, soft.LineWidthPoints, soft.RoundCap)).IsEqualTo(("0000FF", 6, true));
            await Assert.That(soft.LineDashPattern!).IsEquivalentTo(sharp.LineDashPattern!);
        }
    }

    static FloatingShapeElement Box(VerticalAnchor anchor = VerticalAnchor.Page, double top = 50) =>
        new()
        {
            WidthPoints = 100,
            HeightPoints = 60,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = anchor,
            HorizontalPositionPoints = 50,
            VerticalPositionPoints = top,
            FillColorHex = "FF0000",
            LineColorHex = "0000FF",
            LineWidthPoints = 6,
            Softening = new(12)
        };

    static PlacedImage Placed(FloatingShapeElement shape) =>
        new(50, 50, 100, 60, null, Softening: shape.Softening, Shape: shape);

    [Test]
    public async Task A_shape_or_a_text_box_moved_keeps_its_soft_edges()
    {
        var softening = new ImageSoftening(12);
        var box = PictureFiles.Shape(red + softEdge, "E").Elements.OfType<FloatingTextBoxElement>().Single();
        await Assert.That(box.WithAbsolutePosition(10, 20).Softening).IsEqualTo(softening);
        await Assert.That(box.Sized((0, 0, 50, 60), null).Softening).IsEqualTo(softening);
        await Assert.That(box.Chrome()!.Softening).IsEqualTo(softening);
        await Assert.That(Box().WithAbsolutePosition(10, 20).Softening).IsEqualTo(softening);
    }

    [Test]
    public async Task A_shape_drawn_again_is_softened_once()
    {
        var effects = new CountedEffects();
        var pictures = new SoftPictures(effects, 120);
        var shape = Box();
        var first = pictures.Drawn(Placed(shape))!.OfType<PlacedImage>().Single();
        var second = pictures.Drawn(Placed(shape) with {X = 70, Y = 90})!.OfType<PlacedImage>().Single();

        await Assert.That(effects.Drawn).IsEqualTo(1);
        await Assert.That(second.Data).IsSameReferenceAs(first.Data!);
        await Assert.That((second.X - first.X, second.Y - first.Y)).IsEqualTo((20, 40));
    }

    [Test]
    public async Task A_shape_that_cannot_be_softened_is_drawn_sharp()
    {
        var shape = new SoftPictures(null, 120).Drawn(Placed(Box()))!.OfType<PlacedShape>().Single();
        await Assert.That((shape.X, shape.Y, shape.Width, shape.Height)).IsEqualTo((50, 50, 100, 60));
        await Assert.That((shape.Shape.FillColorHex, shape.Shape.LineColorHex)).IsEqualTo(("FF0000", "0000FF"));

        // Past any resolution too
        var far = new SoftPictures(new SkiaImageEffects(), 120).Drawn(Placed(Box()) with {Softening = new(0, 1e9)})!;
        await Assert.That(far.Single()).IsTypeOf<PlacedShape>();
    }

    [Test]
    public async Task A_page_range_of_the_html_keeps_the_shape_on_its_page()
    {
        var document = PicturePainters.Document(Text("one"), Box(VerticalAnchor.Paragraph, 40), new PageBreakElement(), Text("two"));
        foreach (var (page, pictures) in new[] {(1, 1), (2, 0)})
        {
            var html = HtmlExporter.Export(document, new() {EmitDocument = false, Pages = PageRange.Single(page), FontDirectory = ProjectFonts.Directory});
            await Assert.That(Regex.Count(html, "data:image/png")).IsEqualTo(pictures).Because($"page {page}: {html}");
        }
    }

    [Test]
    public async Task The_html_leaves_off_a_shape_below_the_paper()
    {
        // More than a page of text, so where the shape stands is asked of the layout
        var lines = Enumerable.Range(0, 40).Select(_ => Text($"line {_}")).ToArray();
        foreach (var (top, pictures) in new[] {(30, 1), (290, 0)})
        {
            var document = PicturePainters.Document([.. lines, Box(VerticalAnchor.Paragraph, top)]);
            var html = HtmlExporter.Export(document, new() {EmitDocument = false, FontDirectory = ProjectFonts.Directory});
            await Assert.That(Regex.Count(html, "data:image/png")).IsEqualTo(pictures).Because($"{top} points below its paragraph");
        }
    }

    static ParagraphElement Text(string text) =>
        new()
        {
            Runs = [new() {Text = text, Properties = new()}],
            Properties = new()
        };

    static async Task AssertColor(Rgba32 actual, Rgba32 expected, int within, string where)
    {
        var off = Math.Max(Math.Abs(actual.R - expected.R), Math.Max(Math.Abs(actual.G - expected.G), Math.Abs(actual.B - expected.B)));
        await Assert.That(off).IsLessThanOrEqualTo(within).Because($"{where} has {actual} for {expected}");
    }
}
