/// <summary>
/// A picture whose recolour is no colour matrix (one colour made transparent, or black and white), drawn by
/// every painter and written by the HTML export: the same pixels from each, worked out on the picture before
/// it is scaled, as Word and PowerPoint do. What the recolour makes of a colour is
/// <see cref="ImageRecolorTests"/>.
/// </summary>
public class PictureRecolorPaintTests
{
    const string key = "C86432";

    static readonly Rgba32 keyed = new(0xC8, 0x64, 0x32);
    static readonly Rgba32 blue = new(0, 0, 255);

    static readonly ImageRecolor transparent = ImageRecolor.For(new ImageColorChange(key, key.WithOpacity(0)))!;

    // The key colour on the left and blue on the right, 100 by 60 points at (50, 50).
    static FloatingImageElement Picture(byte[] data, ImageRecolor? recolor, double opacity = 1, ImageCrop? crop = null) =>
        new()
        {
            ImageData = data,
            ContentType = "image/png",
            WidthPoints = 100,
            HeightPoints = 60,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = 50,
            VerticalPositionPoints = 50,
            Recolor = recolor,
            Opacity = opacity,
            Crop = crop
        };

    static byte[] Halves { get; } = PicturePainters.Png(20, 12, (x, _) => x < 10 ? keyed : blue);

    [Test]
    public async Task A_colour_made_transparent_shows_what_is_behind_it()
    {
        var green = new FloatingShapeElement
        {
            WidthPoints = 140,
            HeightPoints = 100,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = 30,
            VerticalPositionPoints = 30,
            FillColorHex = "00C000",
            BehindText = true
        };
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(green, Picture(Halves, transparent))))
        {
            await AssertColor(page[70, 80], new(0, 0xC0, 0), painter);
            await AssertColor(page[130, 80], blue, painter);
        }
    }

    [Test]
    public async Task A_picture_goes_black_and_white()
    {
        // The key's luminance is 118 and blue's 18.
        foreach (var (threshold, left) in new[] {(0.4, Color.White), (0.5, Color.Black)})
        {
            foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Picture(Halves, ImageRecolor.For(new ImageBlackAndWhite(threshold))))))
            {
                await AssertColor(page[70, 80], left.ToPixel<Rgba32>(), painter);
                await AssertColor(page[130, 80], new(0, 0, 0), painter);
            }
        }
    }

    [Test]
    public async Task The_other_effects_of_the_blip_are_drawn_with_it()
    {
        // Clear on the left; on the right blue through a ramp from red to yellow, at half opacity on white:
        // 891200 is C48980.
        var recolor = ImageRecolor.For(ImageColorMatrix.Duotone("800000", "FFFF00"), new ImageColorChange(key, key.WithOpacity(0)));
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Picture(Halves, recolor, 0.5))))
        {
            await AssertColor(page[70, 80], new(255, 255, 255), painter);
            await AssertColor(page[130, 80], new(0xC4, 0x88, 0x80), painter);
        }
    }

    [Test]
    public async Task The_colour_is_replaced_before_the_picture_is_scaled()
    {
        // Columns of a pixel, key and blue, drawn at a sixth of their size: with the key made green Word and
        // PowerPoint print 007F80, the halfway of green and blue. Replaced afterwards there would be no key left
        // to find.
        var columns = PicturePainters.Png(600, 360, (x, _) => x % 2 == 0 ? keyed : blue);
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Picture(columns, ImageRecolor.For(new ImageColorChange(key, "00FF00"))))))
        {
            // A scaler of its own each, so a little either way.
            await AssertColor(page[100, 80], new(0, 0x7F, 0x80), painter, 12);
        }
    }

    [Test]
    public async Task The_cleared_colour_leaves_no_edge()
    {
        // Four pixels enlarged, key and blue: between the clear half and the blue one there is a run from
        // white to blue, with nothing of the key in it.
        var small = PicturePainters.Png(4, 2, (x, _) => x < 2 ? keyed : blue);
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Picture(small, transparent))))
        {
            for (var x = 52; x < 148; x++)
            {
                var pixel = page[x, 80];
                await Assert.That(Math.Abs(pixel.R - pixel.G)).IsLessThanOrEqualTo(3).Because($"{painter} at {x}: {pixel}");

                // A PDF's reader scales the colours and the opacity apart, so a little of the key shows there.
                await Assert.That((int) pixel.B).IsGreaterThanOrEqualTo(painter == "PDF" ? 180 : 250).Because($"{painter} at {x}: {pixel}");
            }
        }
    }

    [Test]
    public async Task The_html_has_the_picture_recoloured()
    {
        var document = PicturePainters.Document(Picture(Halves, transparent), Picture(Halves, ImageRecolor.For(new ImageBlackAndWhite(0.4), ImageColorMatrix.Duotone("800000", "FFFF00"))));

        var pictures = PicturePainters.Html(document);

        await Assert.That(pictures.Count).IsEqualTo(2);
        await Assert.That((int) pictures[0][2, 5].A).IsEqualTo(0);
        await AssertColor(pictures[0][15, 5], blue, "HTML");
        await AssertColor(pictures[1][2, 5], new(255, 255, 0), "HTML");
        await AssertColor(pictures[1][15, 5], new(0x80, 0, 0), "HTML");

        // Nothing is left for a filter to do.
        await Assert.That(HtmlExporter.Export(document, new())).DoesNotContain("filter");
    }

    [Test]
    public async Task The_html_recolours_by_a_filter_where_a_filter_can()
    {
        var html = HtmlExporter.Export(PicturePainters.Document(Picture(Halves, ImageRecolor.For(ImageColorMatrix.Grayscale, ImageColorMatrix.Duotone("800000", "FFFF00")))), new());

        await Assert.That(html).Contains($"base64,{Convert.ToBase64String(Halves)}");
        await Assert.That(html).Contains("filter: url(#morph-recolor-0)");
        await Assert.That(Regex.Count(html, "<feColorMatrix ")).IsEqualTo(2);
    }

    [Test]
    public async Task A_picture_repeated_is_recoloured_once()
    {
        // Equal recolours read off two blips find the one bitmap.
        var again = ImageRecolor.For(new ImageColorChange(key, key.WithOpacity(0)));
        var document = PicturePainters.Document(Picture(Halves, transparent), Picture(Halves, null), Picture(Halves, again));
        using var context = new SkiaRenderContext(document.PageSettings, 72);

        var first = context.GetBitmap(Halves, transparent);
        await Assert.That(ReferenceEquals(context.GetBitmap(Halves, again), first)).IsTrue();
        await Assert.That(ReferenceEquals(context.GetBitmap(Halves, null), first)).IsFalse();

        // A recolour that a filter does as the picture is drawn needs no bitmap of its own.
        await Assert.That(ReferenceEquals(context.GetBitmap(Halves, ImageRecolor.For(ImageColorMatrix.Grayscale)), context.GetBitmap(Halves))).IsTrue();

        // The page's SVG holds the picture and its one recoloured copy.
        await Assert.That(PicturePainters.Svg(document).Images.Count).IsEqualTo(2);
    }

    [Test]
    public async Task A_picture_that_cannot_be_read_is_left_out_and_the_page_is_drawn()
    {
        // Recoloured or half clear, one threw where Skia found no picture in it, and nothing was written
        foreach (var data in new byte[][] {[1, 2, 3], [0x89, 0x50, 0x4E, 0x47]})
        {
            foreach (var damaged in new[] {Picture(data, transparent), Picture(data, null, 0.5)})
            {
                var document = PicturePainters.Document(damaged, Picture(Halves, null, crop: new() {Right = 0.5}));
                foreach (var (painter, page) in PicturePainters.Draw(document))
                {
                    await AssertColor(page[100, 80], keyed, painter);
                }

                await Assert.That(HtmlExporter.Export(document, new())).Contains(Convert.ToBase64String(Halves));
            }
        }
    }

    static async Task AssertColor(Rgba32 pixel, Rgba32 expected, string painter, int within = 2)
    {
        await Assert.That((int) pixel.R).IsEqualTo(expected.R).Within(within).Because($"{painter} drew {pixel}");
        await Assert.That((int) pixel.G).IsEqualTo(expected.G).Within(within).Because($"{painter} drew {pixel}");
        await Assert.That((int) pixel.B).IsEqualTo(expected.B).Within(within).Because($"{painter} drew {pixel}");
    }
}
