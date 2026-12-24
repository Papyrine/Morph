/// <summary>
/// A picture of a Word document that is a metafile (an EMF or a WMF): Word 16 draws it wherever it does any other
/// picture, and crops, cuts, lines, mirrors, turns, recolours and softens it as one (its XPS and PDF, 2026-12-25).
/// None of it was drawn on the pages or in the PDF: letters/10 had no signature.
/// </summary>
public class MetafilePictureTests
{
    static readonly Rgba32 red = new(255, 0, 0);
    static readonly Rgba32 blue = new(0, 0, 255);
    static readonly Rgba32 green = new(0, 255, 0);
    static readonly Rgba32 white = new(255, 255, 255);

    // Red on the left, blue at the top right and nothing under that
    static byte[] Emf { get; } = new EmfBuilder()
        .Fill(0x0000FF)
        .Rectangle(0, 0, 500, 1001)
        .Fill(0xFF0000)
        .Rectangle(500, 0, 1001, 500)
        .Build();

    static byte[] Wmf { get; } = new WmfBuilder()
        .Window(0, 0, 1000, 1000)
        .RedFill()
        .Rectangle(0, 0, 500, 1000)
        .Build((0, 0, 1000, 1000));

    // The picture's own frame, 100 by 60 points, mirrored and turned
    static string Frame(string mirror = "", int turn = 0, string geometry = "rect") =>
        PictureFiles.Box(0, 0, 100, 60, geometry, turn).Replace("<a:xfrm ", $"<a:xfrm {mirror} ");

    static async Task AssertPixels(ParsedDocument document, params (int X, int Y, Rgba32 Color)[] pixels)
    {
        foreach (var (painter, page) in PicturePainters.Draw(document))
        {
            foreach (var (x, y, color) in pixels)
            {
                await AssertColor(page[x, y], color, $"{painter} at {x}, {y}");
            }
        }
    }

    static async Task AssertColor(Rgba32 pixel, Rgba32 expected, string where, int within = 1)
    {
        await Assert.That((int) pixel.R).IsEqualTo(expected.R).Within(within).Because($"{where}: {pixel}");
        await Assert.That((int) pixel.G).IsEqualTo(expected.G).Within(within).Because($"{where}: {pixel}");
        await Assert.That((int) pixel.B).IsEqualTo(expected.B).Within(within).Because($"{where}: {pixel}");
    }

    // In the corner of the margins, 20 points in
    static Task AssertInCorner(ParsedDocument document) =>
        AssertPixels(document, (22, 22, red), (68, 78, red), (72, 22, blue), (118, 48, blue), (72, 52, white), (118, 78, white), (18, 50, white), (122, 30, white), (50, 82, white));

    // 50 points across, and as far down
    static Task AssertFloating(ParsedDocument document, int left = 50, int top = 50) =>
        AssertPixels(
            document,
            (left + 2, top + 2, red), (left + 48, top + 58, red), (left + 52, top + 2, blue), (left + 98, top + 28, blue), (left + 52, top + 32, white), (left + 98, top + 58, white),
            (left - 2, top + 30, white), (left + 102, top + 10, white));

    [Test]
    public async Task One_in_the_line_is_drawn()
    {
        await AssertInCorner(PictureFiles.Inline(Emf));
        await AssertPixels(PictureFiles.Inline(Wmf), (22, 22, red), (68, 78, red), (72, 50, white));
    }

    [Test]
    public Task One_in_a_header_is_drawn() =>
        AssertInCorner(PictureFiles.Document(Emf, "<w:p/>", $"<w:p>{PictureFiles.InlineRun()}</w:p>"));

    [Test]
    public Task One_in_a_table_cell_is_drawn() =>
        AssertInCorner(PictureFiles.Document(Emf, Cell(4000, PictureFiles.InlineRun())));

    // A table of one cell, a number of twentieths of a point wide and without margins
    static string Cell(int width, string run) =>
        $"""
         <w:tbl><w:tblPr><w:tblW w:w="{width}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
         <w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr><w:p>{run}</w:p></w:tc></w:tr></w:tbl><w:p/>
         """;

    [Test]
    public async Task One_past_the_edge_of_its_cell_is_cut_there()
    {
        // A cell of 70 points, to 90 across the page; one that is half clear is drawn as pixels
        foreach (var (blip, left, right) in new[] {("", red, blue), ("<a:alphaModFix amt=\"50000\"/>", new(255, 128, 128), new(128, 128, 255))})
        {
            var document = PictureFiles.Document(Emf, Cell(1400, PictureFiles.InlineRun(blip)));
            foreach (var (painter, page) in PicturePainters.Draw(document))
            {
                await AssertColor(page[40, 50], left, painter, 2);
                await AssertColor(page[86, 30], right, painter, 2);
                await AssertColor(page[94, 30], white, painter);
            }
        }
    }

    [Test]
    public Task One_in_a_group_in_the_line_is_drawn() =>
        AssertInCorner(PictureFiles.InInlineGroup(Emf));

    [Test]
    public async Task One_that_floats_is_drawn()
    {
        await AssertFloating(PictureFiles.Floating(Emf));
        await AssertFloating(PictureFiles.Floating(Emf, behind: true));
        await AssertFloating(PictureFiles.InGroup(Emf));
    }

    [Test]
    public async Task One_that_fills_a_shape_is_drawn()
    {
        await AssertFloating(PictureFiles.Filled(Emf));
        await AssertFloating(PictureFiles.FilledInGroup(Emf));
        await AssertInCorner(PictureFiles.FilledInline(Emf));
        await AssertInCorner(PictureFiles.FilledInInlineGroup(Emf));
    }

    [Test]
    public async Task One_on_a_slide_or_a_sheet_is_drawn()
    {
        // Down from the margin of this page, and a sheet's across from it too
        await AssertFloating(PicturePainters.Document([.. PictureFiles.Slide(Emf)]), top: 70);
        await AssertFloating(PicturePainters.Document([.. PictureFiles.SlideFilled(Emf)]), top: 70);
        await AssertFloating(PicturePainters.Document([.. PictureFiles.SheetPicture(Emf)]), 70, 70);
        await AssertFloating(PicturePainters.Document([.. PictureFiles.SheetShape(Emf, PictureFiles.Fill())]), 70, 70);
    }

    [Test]
    public async Task A_crop_leaves_the_rest_in_the_box()
    {
        // The right half over the whole box, and nothing of the left one beside it
        const string half = "<a:srcRect l=\"50000\"/>";
        await AssertPixels(PictureFiles.Inline(Emf, crop: half), (22, 22, blue), (118, 48, blue), (22, 52, white), (118, 78, white), (18, 30, white));
        await AssertPixels(PictureFiles.Floating(Emf, crop: half), (52, 52, blue), (148, 78, blue), (52, 82, white), (48, 60, white));

        // One of less than nothing leaves room beside it
        await AssertPixels(PictureFiles.Inline(Emf, crop: "<a:srcRect l=\"-100000\"/>"), (22, 22, white), (68, 50, white), (72, 50, red), (97, 22, blue), (97, 52, white));
    }

    [Test]
    public async Task It_is_mirrored()
    {
        await AssertPixels(PictureFiles.Inline(Emf, frame: Frame("flipH=\"1\"")), (22, 22, blue), (22, 52, white), (72, 22, red), (118, 78, red));
        await AssertPixels(PictureFiles.Inline(Emf, frame: Frame("flipV=\"1\"")), (22, 22, red), (72, 22, white), (72, 78, blue), (118, 52, blue));
        await AssertPixels(PictureFiles.Inline(Emf, frame: Frame("flipH=\"1\" flipV=\"1\"")), (22, 22, white), (22, 78, blue), (72, 22, red), (118, 78, red));
    }

    [Test]
    public async Task It_is_turned_about_its_middle_after_it_is_mirrored()
    {
        // Its middle at 100, 80
        await AssertPixels(PictureFiles.Floating(Emf, frame: Frame(turn: 90)), (72, 32, red), (128, 78, red), (128, 82, blue), (102, 128, blue), (98, 82, white), (72, 128, white), (55, 80, white), (145, 80, white));
        await AssertPixels(PictureFiles.Floating(Emf, frame: Frame("flipH=\"1\"", 90)), (72, 82, red), (128, 128, red), (128, 32, blue), (102, 78, blue), (98, 32, white), (55, 80, white));
        await AssertPixels(PictureFiles.InInlineGroup(Emf, frame: Frame(turn: 180)), (118, 22, red), (72, 78, red), (68, 78, blue), (22, 52, blue), (22, 22, white));
    }

    [Test]
    public async Task A_turned_one_in_the_line_is_cut_to_its_paragraph()
    {
        // Its middle at 70, 50, its paragraph from 20 down to 80 and a little past that, and its turned box from 0 to 100
        var document = PictureFiles.Inline(Emf, frame: Frame(turn: 90));
        await AssertPixels(document, (42, 22, red), (98, 48, red), (98, 52, blue), (72, 78, blue), (68, 78, white), (42, 16, white), (98, 97, white));

        // So is any picture cut to an outline, with the line round that, which had run on to 104
        const string line = """<a:ln w="50800"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>""";
        var solid = PicturePainters.Png(10, 6, (_, _) => red);
        foreach (var picture in new[] {Emf, solid})
        {
            await AssertPixels(PictureFiles.Inline(picture, properties: line, frame: Frame(turn: 90, geometry: "ellipse")), (70, 30, red), (38, 50, green), (70, 101, white), (70, 97, white));
        }
    }

    [Test]
    public async Task Its_line_lies_round_its_box()
    {
        const string line = """<a:ln w="50800"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:miter lim="800000"/></a:ln>""";
        await AssertPixels(PictureFiles.Floating(Emf, properties: line), (47, 80, green), (153, 80, green), (100, 47, green), (100, 113, green), (52, 80, red), (148, 60, blue), (120, 100, white));
        await AssertPixels(PictureFiles.Floating(Emf, properties: line, frame: Frame(turn: 90)), (68, 80, green), (132, 80, green), (100, 28, green), (100, 132, green), (75, 50, red));
    }

    [Test]
    public async Task It_is_cut_to_an_outline()
    {
        await AssertPixels(PictureFiles.Floating(Emf, frame: Frame(geometry: "ellipse")), (53, 53, white), (53, 107, white), (147, 53, white), (53, 80, red), (98, 52, red), (102, 52, blue), (146, 78, blue));
        await AssertPixels(PictureFiles.Inline(Emf, frame: Frame(geometry: "hexagon")), (22, 23, white), (25, 50, red), (60, 23, red), (110, 40, blue), (117, 24, white));

        // Two boxes that lie over each other in the middle, which is no hole in it nor in any other picture
        const string boxes =
            """
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="762000"/></a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="60">
            <a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="40" y="0"/></a:lnTo><a:lnTo><a:pt x="40" y="40"/></a:lnTo><a:lnTo><a:pt x="0" y="40"/></a:lnTo><a:close/>
            <a:moveTo><a:pt x="20" y="20"/></a:moveTo><a:lnTo><a:pt x="80" y="20"/></a:lnTo><a:lnTo><a:pt x="80" y="60"/></a:lnTo><a:lnTo><a:pt x="20" y="60"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>
            """;
        foreach (var picture in new[] {Emf, PicturePainters.Png(200, 120, (x, _) => x < 100 ? red : blue)})
        {
            await AssertPixels(PictureFiles.Inline(picture, frame: boxes), (30, 30, red), (50, 50, red), (50, 70, red), (30, 70, white), (80, 45, blue), (80, 30, white), (110, 60, white));

            // A ring's inner outline runs the other way
            await AssertPixels(PictureFiles.Inline(picture, frame: Frame(geometry: "donut")), (25, 50, red), (60, 50, white), (80, 40, white), (22, 22, white));
        }
    }

    [Test]
    public async Task It_is_recoloured()
    {
        // Red's luminance is 54 and blue's 18
        await AssertPixels(PictureFiles.Inline(Emf, "<a:grayscl/>"), (40, 50, new(54, 54, 54)), (100, 30, new(18, 18, 18)), (100, 60, white));
        await AssertPixels(PictureFiles.Inline(Emf, """<a:clrChange><a:clrFrom><a:srgbClr val="FF0000"/></a:clrFrom><a:clrTo><a:srgbClr val="00FF00"/></a:clrTo></a:clrChange>"""), (40, 50, green), (100, 30, blue));
    }

    [Test]
    public async Task A_colour_that_goes_clear_shows_what_is_behind_the_picture_and_not_the_rest_of_it()
    {
        // Blue over the right of red. Blue made clear leaves nothing there, and no red either.
        var overlapped = new EmfBuilder()
            .Fill(0x0000FF)
            .Rectangle(0, 0, 1001, 1001)
            .Fill(0xFF0000)
            .Rectangle(500, 0, 1001, 1001)
            .Build();
        const string clear = """<a:clrChange><a:clrFrom><a:srgbClr val="0000FF"/></a:clrFrom><a:clrTo><a:srgbClr val="0000FF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>""";
        const string faint = "<a:alphaModFix amt=\"50000\"/>";
        foreach (var (painter, page) in PicturePainters.Draw(PictureFiles.Inline(overlapped, clear)))
        {
            await AssertColor(page[40, 50], red, painter);
            await AssertColor(page[100, 50], white, painter);
        }

        // Half clear, it is drawn whole and then thinned
        foreach (var document in new[] {PictureFiles.Inline(overlapped, faint), PictureFiles.Filled(overlapped, faint)})
        {
            var shift = document.Elements.OfType<FloatingShapeElement>().Any() ? 30 : 0;
            foreach (var (painter, page) in PicturePainters.Draw(document))
            {
                await AssertColor(page[40 + shift, 50 + shift], new(255, 128, 128), painter, 2);
                await AssertColor(page[100 + shift, 50 + shift], new(128, 128, 255), painter, 2);
            }
        }

        // What a crop leaves of it is cropped once: red over a third of the box
        foreach (var (painter, page) in PicturePainters.Draw(PictureFiles.Inline(Emf, faint, crop: "<a:srcRect l=\"25000\"/>")))
        {
            await AssertColor(page[48, 50], new(255, 128, 128), painter, 2);
            await AssertColor(page[58, 30], new(128, 128, 255), painter, 2);
            await AssertColor(page[58, 60], white, painter);
        }

        // In a shape that is softened too, where one that leaves every colour whole is done once
        foreach (var (painter, page) in PicturePainters.Draw(PictureFiles.Filled(Emf, "<a:lum bright=\"20000\"/>", """<a:effectLst><a:softEdge rad="63500"/></a:effectLst>""")))
        {
            await AssertColor(page[80, 80], new(255, 51, 51), painter, 2);
        }

        foreach (var (painter, page) in PicturePainters.Draw(PictureFiles.Filled(overlapped, clear, """<a:effectLst><a:softEdge rad="63500"/></a:effectLst>""")))
        {
            await AssertColor(page[80, 80], red, painter, 2);
            await AssertColor(page[120, 80], white, painter, 2);
        }
    }

    [Test]
    public async Task It_is_softened()
    {
        const string soft = """<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""";
        foreach (var document in new[] {PictureFiles.Floating(Emf, properties: soft), PictureFiles.Filled(Emf, properties: soft)})
        {
            foreach (var (painter, page) in PicturePainters.Draw(document))
            {
                // Its edge at 50, half clear at 60.8 and whole past 70
                await AssertColor(page[51, 80], new(255, 249, 249), painter, 8);
                await AssertColor(page[60, 80], new(255, 136, 136), painter, 14);
                await AssertColor(page[75, 80], red, painter, 2);
                await AssertColor(page[125, 100], white, painter, 2);
            }
        }
    }

    [Test]
    public async Task It_is_read_once_and_only_as_a_metafile()
    {
        var picture = Emf.ToArray();
        await Assert.That(MetafileDrawing.For(picture, "image/x-emf")).IsNotNull().And.IsSameReferenceAs(MetafileDrawing.For(picture, "image/emf")!);
        await Assert.That(MetafileDrawing.For(picture, "image/png")).IsNull();
        await Assert.That(MetafileDrawing.For([], "image/x-emf")).IsNull();
        await Assert.That(MetafileDrawing.For([1, 2, 3], "image/x-wmf")).IsNull();

        // The shape of its frame, for its letters
        await Assert.That(MetafileDrawing.For(picture, "image/x-emf")!.Aspect).IsEqualTo(1).Within(0.001);
        var wide = new WmfBuilder().Window(0, 0, 1000, 1000).RedFill().Rectangle(0, 0, 500, 1000).Build((0, 0, 2000, 1000));
        await Assert.That(MetafileDrawing.For(wide, "image/x-wmf")!.Aspect).IsEqualTo(2).Within(0.001);
    }

    // "Hi" on a baseline at half the frame's height, in a font whose size is a fifth of that
    static MetafileDrawing Text(double degrees) =>
        new([new MetafileText("Hi", 0.5, 0.5, "Aptos", 0.2, false, false, false, "000000", MetafileTextAlign.Left, MetafileTextBaseline.Baseline, degrees)])
        {
            Aspect = 2
        };

    [Test]
    // In a box of the frame's shape, twice as wide and twice as tall
    [Arguments(0, 200, 100, 20, 1, 0)]
    [Arguments(0, 400, 100, 20, 2, 0)]
    [Arguments(0, 200, 200, 40, 0.5, 0)]
    [Arguments(30, 200, 100, 20, 1, 30)]
    // Its letters run up the page, so a wider box makes them taller across their line
    [Arguments(90, 400, 100, 40, 0.5, 90)]
    [Arguments(-90, 400, 100, 40, 0.5, -90)]
    // Between the two the line is longer by 1.803 and lies flatter
    [Arguments(30, 400, 100, 22.188, 1.625, 16.102)]
    public async Task Its_letters_are_stretched_with_it(double degrees, double width, double height, double size, double widened, double turned)
    {
        var drawing = Text(degrees);
        var made = ((MetafileText) drawing.Items[0]).In(width, height, drawing.Aspect);
        await Assert.That(made.Size).IsEqualTo(size).Within(0.001);
        await Assert.That(made.Widened).IsEqualTo(widened).Within(0.001);
        await Assert.That(made.Degrees).IsEqualTo(turned).Within(0.001);
    }

    [Test]
    public async Task Every_painter_and_the_html_stretch_its_letters()
    {
        // An em of 100pt tall, on the frame's shape and in a box twice as wide
        var drawing = new MetafileDrawing([new MetafileText("HH", 0.1, 0.75, "Aptos", 0.5, false, false, false, "000000", MetafileTextAlign.Left, MetafileTextBaseline.Baseline, 0)])
        {
            Aspect = 1
        };
        var narrow = Widths(drawing, 100);
        var wide = Widths(drawing, 200);
        for (var index = 0; index < narrow.Count; index++)
        {
            await Assert.That(narrow[index].Width).IsBetween(50, 80).Because(narrow[index].Painter);
            await Assert.That((double) wide[index].Width / narrow[index].Width).IsEqualTo(2).Within(0.06).Because(narrow[index].Painter);
        }

        await Assert.That(MetafileSvg.Write(drawing, 200, 100)!).Contains(" transform=\"translate(20) scale(2 1) translate(-20)\"");
        await Assert.That(MetafileSvg.Write(drawing, 100, 100)!).DoesNotContain("scale");
    }

    // From the left of the first letter to the right of the last
    static List<(string Painter, int Width)> Widths(MetafileDrawing drawing, double width)
    {
        var picture = new FloatingImageElement
        {
            ImageData = [1],
            Metafile = drawing,
            WidthPoints = width,
            HeightPoints = 100,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = 50,
            VerticalPositionPoints = 50
        };
        return
        [
            .. PicturePainters.Draw(PicturePainters.Document(picture)).Select(drawn =>
            {
                var inked = Enumerable.Range(0, 300).Where(x => Enumerable.Range(0, 300).Any(y => drawn.Page[x, y].R < 100)).ToList();
                return (drawn.Painter, inked[^1] - inked[0] + 1);
            })
        ];
    }

    [Test]
    public async Task One_that_has_to_be_pixels_is_drawn_once_with_the_fonts_of_the_page()
    {
        var fonts = new RenderFonts(1.5, null, "fonts");
        var effects = new CountedEffects();
        var pictures = new SoftPictures(effects, 120, fonts);
        var picture = new PlacedImage(50, 50, 100, 60, null, Opacity: 0.5, Metafile: [new PlacedShape(0, 0, 100, 60, new() {WidthPoints = 100, HeightPoints = 60, FillColorHex = "FF0000"})]);

        var first = (PlacedImage) pictures.Drawn(picture)!.Single();
        var second = (PlacedImage) pictures.Drawn(picture with {X = 70, RotationDegrees = 30})!.Single();

        await Assert.That(effects.Drawn).IsEqualTo(1);
        await Assert.That(effects.Fonts).IsSameReferenceAs(fonts);
        await Assert.That((effects.Width, effects.Height)).IsEqualTo((167, 100));
        await Assert.That(second.Data).IsSameReferenceAs(first.Data!);
        await Assert.That((first.X, first.Y, first.Width, first.Height, first.Opacity)).IsEqualTo((50, 50, 100, 60, 0.5));
        await Assert.That((second.X, second.RotationDegrees, second.Metafile)).IsEqualTo((70, 30, null));

        // With no backend to draw it, it is what it draws, whole
        var shape = (PlacedShape) new SoftPictures(null, 120).Drawn(picture)!.Single();
        await Assert.That((shape.X, shape.Y, shape.Width)).IsEqualTo((50, 50, 100));
        await Assert.That(new SoftPictures(effects, 120).Drawn(picture with {Metafile = null})).IsNull();
    }

    // One with soft edges, one that fills a shape with them, one half clear and one whose red goes clear
    static string FourInPixels { get; } =
        PictureFiles.InlineRun(properties: """<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""") +
        PictureFiles.FilledRun(properties: """<a:effectLst><a:softEdge rad="63500"/></a:effectLst>""") +
        PictureFiles.InlineRun("<a:alphaModFix amt=\"50000\"/>") +
        PictureFiles.InlineRun("""<a:clrChange><a:clrFrom><a:srgbClr val="FF0000"/></a:clrFrom><a:clrTo><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>""");

    static ParsedDocument WithHeader(byte[] picture, int pages) =>
        PictureFiles.Document(
            picture,
            string.Concat(Enumerable.Repeat("<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>", pages - 1)) + "<w:p/>",
            $"<w:p>{FourInPixels}</w:p>");

    // Every picture of its pages that has to be pixels, and how many of them were drawn
    static (int Pages, int Pictures, int Drawn) Counted(ParsedDocument document)
    {
        var laidOut = ImageSharpDocumentConverter.Layout(document, new());
        var effects = new CountedEffects();
        var pictures = new SoftPictures(effects, 120);
        var drawn = laidOut.Pages
            .SelectMany(page => page.Items.OfType<PlacedImage>().Concat(DocumentConverter.Lines(page.Items).SelectMany(_ => _.Images)))
            .SelectMany(Parts)
            .Count(_ => pictures.Drawn(_) != null);
        return (laidOut.Pages.Count, drawn, effects.Drawn);

        // A shape in the line is what it is made of
        static IEnumerable<PlacedImage> Parts(PlacedImage image) =>
            image.Composed?.OfType<PlacedImage>().SelectMany(Parts) ?? [image];
    }

    [Test]
    public async Task One_that_repeats_is_drawn_into_pixels_once()
    {
        // In the header of five pages, and in four rows of a table
        await Assert.That(Counted(WithHeader(Emf, 5))).IsEqualTo((5, 20, 4));
        await Assert.That(Counted(PictureFiles.Document(Emf, string.Concat(Enumerable.Repeat(Cell(4000, PictureFiles.InlineRun("<a:alphaModFix amt=\"50000\"/>")), 4))))).IsEqualTo((2, 4, 1));

        // Two of one size are two, as is one at another size or with another crop

        var one = Faint(Emf);
        var others = PicturePainters.Document(one, one, Faint(Wmf), Faint(Emf, width: 80), Faint(Emf, crop: new() {Left = 0.5}), Faint(Emf, crop: new() {Right = 0.5}));
        await Assert.That(Counted(others)).IsEqualTo((1, 6, 5));
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(one, Faint(Wmf, down: 120), Faint(Emf, down: 190, recolor: ImageColorMatrix.Grayscale))))
        {
            await AssertColor(page[120, 60], new(128, 128, 255), painter, 2);
            await AssertColor(page[120, 150], white, painter, 2);
            await AssertColor(page[60, 150], new(255, 128, 128), painter, 2);

            // Red's luminance of 54, thinned
            await AssertColor(page[60, 210], new(155, 155, 155), painter, 2);
        }
    }

    // 50 points across and half clear
    static FloatingImageElement Faint(byte[] picture, double width = 100, double down = 50, ImageCrop? crop = null, ImageRecolorStep? recolor = null) =>
        new()
        {
            ImageData = picture,
            ContentType = ReferenceEquals(picture, Wmf) ? "image/x-wmf" : "image/x-emf",
            WidthPoints = width,
            HeightPoints = 60,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = 50,
            VerticalPositionPoints = down,
            Crop = crop,
            Opacity = 0.5,
            Recolor = recolor == null ? null : ImageRecolor.For(recolor)
        };

    [Test]
    public async Task A_pdf_holds_one_that_repeats_once()
    {
        var two = Pdf(2);
        var eight = Pdf(8);

        await Assert.That(two.Images).IsGreaterThanOrEqualTo(4);
        await Assert.That(eight.Images).IsEqualTo(two.Images);

        // A page is little more than its own dictionary
        await Assert.That((eight.Length - two.Length) / 6).IsLessThan(2000);

        static (int Images, int Length) Pdf(int pages)
        {
            var pdf = PdfRenderer.Render(WithHeader(Emf, pages), new()
            {
                FontDirectory = ProjectFonts.Directory
            });
            return (Regex.Count(Encoding.Latin1.GetString(pdf), "/Subtype/Image"), pdf.Length);
        }
    }

    [Test]
    public async Task The_html_has_it_recoloured()
    {
        // No filter makes a picture black and white: red's luminance is 54 and blue's 18
        var document = PictureFiles.Document(
            Emf,
            $"<w:p>{PictureFiles.InlineRun("<a:biLevel thresh=\"15000\"/>")}{PictureFiles.InlineRun()}{PictureFiles.InlineRun("<a:grayscl/>")}</w:p>");
        var html = HtmlExporter.Export(document, new() {EmitDocument = false});
        var drawings = Regex.Matches(html, "data:image/svg\\+xml;base64,([^\"]*)")
            .Select(_ => Encoding.UTF8.GetString(Convert.FromBase64String(_.Groups[1].Value)))
            .ToList();

        await Assert.That(drawings.Count).IsEqualTo(3);
        await Assert.That(drawings[0]).Contains("#FFFFFF").And.Contains("#000000").And.DoesNotContain("#FF0000");
        await Assert.That(drawings[1]).Contains("#FF0000").And.Contains("#0000FF");

        // Grey is a filter's
        await Assert.That(drawings[2]).IsEqualTo(drawings[1]);
        await Assert.That(html).Contains("filter: url(#morph-recolor-0)");
    }
}
