using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Soft edges (<c>a:softEdge</c>) and blur (<c>a:blur</c>) of a picture: how they are read, the pixels they make
/// beside those of the 120-dpi bitmaps Word 16 writes to its XPS (which PowerPoint 16's slides agree with,
/// 2026-12-24), and every painter and the HTML export drawing them.
/// </summary>
public class PictureSofteningTests
{
    static readonly Rgba32 blue = new(0, 0, 255);
    static readonly Rgba32 red = new(255, 0, 0);

    static byte[] Solid { get; } = PicturePainters.Png(20, 12, (_, _) => blue);

    [Test]
    // The alpha of every fifth or tenth pixel in from the picture's left edge. Word cuts the picture back by a
    // whole number of pixels, which this does not.
    [Arguments(12, 5, new[] { 5, 26, 76, 150, 213, 245, 254, 255 })]
    [Arguments(24, 10, new[] { 7, 31, 87, 161, 220, 247, 254, 255 })]
    public async Task A_soft_edge_fades_as_Word_prints_it(double radius, int step, int[] made)
    {
        var drawn = Drawn(Placed(Solid, new(radius)) with {Width = 300, Height = 180});

        // The picture's own size, at 120 to the inch.
        await Assert.That((drawn.Width, drawn.Height)).IsEqualTo((500, 300));
        for (var index = 0; index < made.Length; index++)
        {
            await Assert.That((int) drawn[index * step + step - 1, 150].A).IsEqualTo(made[index]).Within(step).Because($"{index * step + step - 1} pixels in");
        }

        await AssertColor(drawn[80, 150], blue);
    }

    [Test]
    public async Task A_soft_edge_takes_the_picture_s_own_alpha_with_it()
    {
        // Half clear on the left and opaque on the right: each fades from the outside and neither where they
        // meet, and the colours are not blurred.
        var step = PicturePainters.Png(100, 60, (x, _) => x < 50 ? new(0, 0, 255, 96) : red);
        var drawn = Drawn(Placed(step, new(12)));
        await Assert.That((int) drawn[19, 50].A).IsEqualTo(56).Within(4);
        await AssertColor(drawn[80, 50], new(0, 0, 255, 96));
        await AssertColor(drawn[86, 50], red);
        await Assert.That((int) drawn[167 - 20, 50].A).IsEqualTo(150).Within(5);
    }

    [Test]
    public async Task A_hole_in_a_picture_grows()
    {
        // The hole is 30 to 70 points across and 20 to 40 down.
        var holed = PicturePainters.Png(500, 300, (x, y) => x is >= 150 and < 350 && y is >= 100 and < 200 ? new(0, 0, 0, 0) : blue);
        var drawn = Drawn(Placed(holed, new(4)));

        // Half gone 3.6 points out from the hole's left side, 24 pixels from the picture's own, and all there
        // twice as far out.
        await Assert.That((int) drawn[50 - 6, 50].A).IsEqualTo(128).Within(25);
        await Assert.That((int) drawn[50 - 13, 50].A).IsGreaterThan(245);
        await Assert.That((int) drawn[60, 50].A).IsEqualTo(0);

        // A disc goes round the corner of the hole, so 4.5 points diagonally out from it more is left than
        // 3.2 points straight out.
        await Assert.That((int) drawn[50 - 6, 33 - 6].A).IsGreaterThan(200);
    }

    [Test]
    public async Task A_blur_spreads_out_of_the_picture_with_its_alpha()
    {
        // Half clear, which Word blurs as it does an opaque one.
        var drawn = Drawn(Placed(PicturePainters.Png(20, 12, (_, _) => new(0, 0, 255, 128)), new(0, 12)), out var placed);

        // The radius on every side, 20 pixels.
        await Assert.That((drawn.Width, drawn.Height)).IsEqualTo((167 + 40, 100 + 40));
        await Assert.That(placed.X).IsEqualTo(50 - 12).Within(0.1f);
        await Assert.That(placed.Y).IsEqualTo(50 - 12).Within(0.1f);
        await Assert.That(placed.Width).IsEqualTo(124).Within(0.2f);
        var made = new[] {1, 7, 26, 60, 96, 118, 126, 128};
        for (var index = 0; index < made.Length; index++)
        {
            await Assert.That((int) drawn[index * 5 + 4, 70].A).IsEqualTo(made[index]).Within(3).Because($"{index * 5 + 4} pixels in");
        }
    }

    [Test]
    public async Task A_blur_that_does_not_grow_is_cut_at_the_picture_s_box()
    {
        var drawn = Drawn(Placed(Solid, new(0, 12, false)));
        await Assert.That((drawn.Width, drawn.Height)).IsEqualTo((167, 100));

        // Half of it is outside.
        await Assert.That((int) drawn[0, 50].A).IsEqualTo(135).Within(5);
    }

    [Test]
    public async Task A_blur_mixes_the_colours_and_a_soft_edge_does_not()
    {
        var halves = PicturePainters.Png(100, 60, (x, _) => x < 50 ? blue : red);
        await AssertColor(Drawn(Placed(halves, new(0, 12, false)))[83, 50], new(128, 0, 128), 8);
        await AssertColor(Drawn(Placed(halves, new(12)))[81, 50], blue);
    }

    [Test]
    public async Task The_picture_s_line_is_softened_with_it()
    {
        // A 6pt line lies outside the picture, so the soft edge starts from the line's own outer edge: half
        // of it is gone 3.6 points into the line, and the picture's edge is whole.
        var drawn = Drawn(Placed(Solid, new(4)) with {Outline = new(6, "00A000", 1)}, out var placed);
        await Assert.That((drawn.Width, drawn.Height)).IsEqualTo((167 + 20, 100 + 20));
        await Assert.That(placed.X).IsEqualTo(44).Within(0.1f);
        await Assert.That((int) drawn[6, 60].A).IsEqualTo(140).Within(25);
        await AssertColor(drawn[9, 60] with {A = 255}, new(0, 160, 0), 8);
        await AssertColor(drawn[13, 60], blue);
    }

    [Test]
    public async Task A_picture_smaller_than_its_soft_edge_is_gone()
    {
        var drawn = Drawn(Placed(Solid, new(80)));
        await Assert.That((int) drawn[83, 50].A).IsEqualTo(0);
    }

    [Test]
    public async Task A_picture_with_nothing_to_soften_is_itself()
    {
        var image = Placed(Solid, null);
        await Assert.That(new SoftPictures(new SkiaImageEffects(), 120).Soften(image)).IsSameReferenceAs(image);

        // And with no backend to draw it, or nothing one can draw, it stays as sharp as it is.
        var soft = Placed(Solid, new(12));
        await Assert.That(new SoftPictures(null, 120).Soften(soft)).IsSameReferenceAs(soft);
        var unreadable = Placed([1, 2, 3], new(12));
        await Assert.That(new SoftPictures(new SkiaImageEffects(), 120).Soften(unreadable)).IsSameReferenceAs(unreadable);
    }

    [Test]
    public async Task A_picture_used_again_is_drawn_once()
    {
        var effects = new CountedEffects();
        var pictures = new SoftPictures(effects, 120);
        var first = pictures.Soften(Placed(Solid, new(12)));
        var second = pictures.Soften(Placed(Solid, new(12)) with {X = 70, RotationDegrees = 30, FlipHorizontal = true});

        await Assert.That(effects.Drawn).IsEqualTo(1);
        await Assert.That(second.Data).IsSameReferenceAs(first.Data!);
        await Assert.That((second.X, second.RotationDegrees, second.FlipHorizontal)).IsEqualTo((70, 30, true));
    }

    [Test]
    public async Task An_enormous_picture_is_drawn_smaller()
    {
        var effects = new CountedEffects();
        var pictures = new SoftPictures(effects, 192);
        pictures.Soften(Placed(Solid, new(0, 5000)) with {Width = 20000, Height = 10000});
        await Assert.That((long) effects.Width * effects.Height).IsBetween(2_000_000, 9_500_000);

        // Past any resolution, nothing is drawn.
        pictures.Soften(Placed(Solid, new(0, 1e9)));
        await Assert.That(effects.Drawn).IsEqualTo(1);
    }

    [Test]
    public async Task Every_painter_draws_a_soft_edge()
    {
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Floating(new(12)))))
        {
            // The edge at 50, half clear at 60.8 and whole past 70.
            await AssertColor(page[51, 80], new(249, 249, 255), 8, painter);
            await AssertColor(page[60, 80], new(136, 136, 255), 14, painter);
            await AssertColor(page[75, 80], blue, 2, painter);
            await AssertColor(page[80, 51], new(249, 249, 255), 8, painter);
        }
    }

    [Test]
    public async Task Every_painter_draws_a_blur()
    {
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Floating(new(0, 12)))))
        {
            // Half clear at the edge, at 50, and nothing 12 points out.
            await AssertColor(page[37, 80], new(255, 255, 255), 2, painter);
            await AssertColor(page[46, 80], new(206, 206, 255), 20, painter);
            await AssertColor(page[53, 80], new(49, 49, 255), 20, painter);
            await AssertColor(page[65, 80], blue, 2, painter);
        }
    }

    [Test]
    public async Task Every_painter_turns_a_soft_picture_about_its_middle()
    {
        // 100 by 60 at (50, 50), a quarter turn on: 70 to 130 across and 30 to 130 down.
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Floating(new(6), 90))))
        {
            await AssertColor(page[100, 28], new(255, 255, 255), 2, painter);
            await AssertColor(page[100, 45], blue, 2, painter);
            await AssertColor(page[67, 80], new(255, 255, 255), 2, painter);
            await AssertColor(page[85, 80], blue, 2, painter);
        }
    }

    [Test]
    public async Task The_html_has_the_picture_softened()
    {
        using var soft = PicturePainters.Html(PicturePainters.Document(Floating(new(12)))).Single();
        await Assert.That((soft.Width, soft.Height)).IsEqualTo((208, 125));
        await Assert.That((int) soft[22, 62].A).IsEqualTo(124).Within(8);

        // One in the line too, whose blur takes no room there.
        var line = new ParagraphElement
        {
            Runs =
            [
                new()
                {
                    Text = "",
                    InlineImageData = Solid,
                    InlineImageContentType = "image/png",
                    InlineImageWidthPoints = 100,
                    InlineImageHeightPoints = 60,
                    InlineImageSoftening = new(0, 12)
                }
            ],
            Properties = new()
        };
        var html = HtmlExporter.Export(PicturePainters.Document(line), new() {EmitDocument = false});
        await Assert.That(html).Contains("margin: -12").And.Contains("width=\"165\"");
        using var blurred = PicturePainters.Html(PicturePainters.Document(line)).Single();
        await Assert.That((int) blurred[25, 80].A).IsEqualTo(128).Within(8);
    }

    [Test]
    [Arguments("", null, null, null)]
    [Arguments("<a:effectLst/>", null, null, null)]
    [Arguments("""<a:effectLst><a:softEdge rad="0"/></a:effectLst>""", null, null, null)]
    [Arguments("""<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""", 12d, 0d, true)]
    [Arguments("""<a:effectLst><a:blur rad="38100"/></a:effectLst>""", 0d, 3d, true)]
    [Arguments("""<a:effectLst><a:blur rad="38100" grow="0"/><a:softEdge rad="12700"/></a:effectLst>""", 1d, 3d, false)]
    public async Task The_effect_list_is_read(string effects, double? edge, double? blur, bool? spreads)
    {
        var properties = new A.ShapeProperties($"""<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{effects}</a:spPr>""");
        await Assert.That(BlipReader.ReadSoftening(properties)).IsEqualTo(edge == null ? null : new ImageSoftening(edge.Value, blur!.Value, spreads!.Value));
        await Assert.That(BlipReader.ReadSoftening(null)).IsNull();
    }

    [Test]
    public async Task Word_and_PowerPoint_pictures_are_read_with_it()
    {
        const string effects = """<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""";
        var softening = new ImageSoftening(12);

        var run = PictureFiles.Inline(Solid, properties: effects).Elements.OfType<ParagraphElement>().First().Runs.Single(_ => _.InlineImageData != null);
        await Assert.That(run.InlineImageSoftening).IsEqualTo(softening);
        await Assert.That(PictureFiles.Floating(Solid, properties: effects).Elements.OfType<FloatingImageElement>().Single().Softening).IsEqualTo(softening);
        await Assert.That(PictureFiles.Slide(Solid, properties: effects).OfType<FloatingImageElement>().Single().Softening).IsEqualTo(softening);
        await Assert.That(PictureFiles.SlideFilled(Solid, properties: effects).OfType<FloatingImageElement>().Single().Softening).IsEqualTo(softening);
    }

    [Test]
    public async Task A_picture_in_the_line_is_drawn_with_it()
    {
        const string effects = """<a:effectLst><a:softEdge rad="152400"/></a:effectLst>""";
        foreach (var (painter, page) in PicturePainters.Draw(PictureFiles.Inline(Solid, properties: effects)))
        {
            // In the corner of the margins, 20 points in.
            await AssertColor(page[21, 50], new(249, 249, 255), 8, painter);
            await AssertColor(page[60, 50], blue, 2, painter);
        }
    }

    static FloatingImageElement Floating(ImageSoftening softening, double rotation = 0) =>
        new()
        {
            ImageData = Solid,
            ContentType = "image/png",
            WidthPoints = 100,
            HeightPoints = 60,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = 50,
            VerticalPositionPoints = 50,
            RotationDegrees = rotation,
            Softening = softening
        };

    static PlacedImage Placed(byte[] data, ImageSoftening? softening) =>
        new(50, 50, 100, 60, data, Softening: softening);

    static Image<Rgba32> Drawn(PlacedImage image) =>
        Drawn(image, out _);

    static Image<Rgba32> Drawn(PlacedImage image, out PlacedImage placed)
    {
        placed = new SoftPictures(new SkiaImageEffects(), 120).Soften(image);
        return Image.Load<Rgba32>(placed.Data!);
    }

    static async Task AssertColor(Rgba32 actual, Rgba32 expected, int within = 1, string painter = "Skia")
    {
        await Assert.That((int) actual.R).IsEqualTo(expected.R).Within(within).Because($"{painter} drew {actual}");
        await Assert.That((int) actual.G).IsEqualTo(expected.G).Within(within).Because($"{painter} drew {actual}");
        await Assert.That((int) actual.B).IsEqualTo(expected.B).Within(within).Because($"{painter} drew {actual}");
        await Assert.That((int) actual.A).IsEqualTo(expected.A).Within(within).Because($"{painter} drew {actual}");
    }

    // Counts what it is asked for, and hands back an opaque picture.
    sealed class CountedEffects : IImageEffects
    {
        public int Drawn { get; private set; }

        public int Width { get; private set; }

        public int Height { get; private set; }

        public byte[]? Bake(byte[] data, ImageRecolor? recolor, double opacity) => null;

        public byte[]? Draw(PlacedImage image, int width, int height, int dpi)
        {
            Drawn++;
            Width = width;
            Height = height;
            var pixels = new byte[width * height * 4];
            pixels.AsSpan().Fill(255);
            return pixels;
        }
    }
}
