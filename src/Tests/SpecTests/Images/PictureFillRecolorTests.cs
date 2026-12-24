/// <summary>
/// The colour effects of a picture that fills a shape, wherever the shape stands: Word 16, PowerPoint 16 and
/// Excel 16 draw them as those of a picture (duotone, greyscale, washout, black and white, a colour made
/// transparent, stretched and tiled, 2026-12-24). What an effect makes of a colour is
/// <see cref="ImageRecolorTests"/>.
/// </summary>
public class PictureFillRecolorTests
{
    const string clear = """<a:clrChange><a:clrFrom><a:srgbClr val="C86432"/></a:clrFrom><a:clrTo><a:srgbClr val="C86432"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>""";
    const string duotone = """<a:duotone><a:srgbClr val="800000"/><a:srgbClr val="FFFF00"/></a:duotone>""";
    const string half = """<a:alphaModFix amt="50000"/>""";

    // A picture that names no resolution is of 96 dpi, and its tile here as large as its shape
    const string tile = """<a:tile tx="0" ty="0" sx="133333" sy="133333" flip="none" algn="tl"/>""";

    static readonly Rgba32 keyed = new(0xC8, 0x64, 0x32);
    static readonly Rgba32 blue = new(0, 0, 255);

    // The key colour on the left and blue on the right.
    static byte[] Halves { get; } = PicturePainters.Png(100, 60, (x, _) => x < 50 ? keyed : blue);

    // What the picture fills, and where the 100 by 60 points of it begin on a page of 300
    static (ParsedDocument Document, int X, int Y) Fill(string carrier, string blip) =>
        carrier switch
        {
            "Word shape" => (PictureFiles.Filled(Halves, blip), 50, 50),
            "Word shape behind the text" => (PictureFiles.Filled(Halves, blip, behind: true), 50, 50),
            "Word tiles" => (PictureFiles.Filled(Halves, blip, fill: tile), 50, 50),
            "Word group's shape" => (PictureFiles.FilledInGroup(Halves, blip), 50, 50),
            "Word group's shape behind the text" => (PictureFiles.FilledInGroup(Halves, blip, behind: true), 50, 50),
            "Word shape in the line" => (PictureFiles.FilledInline(Halves, blip), 20, 20),
            "Word shape of a group in the line" => (PictureFiles.FilledInInlineGroup(Halves, blip), 20, 20),
            "Word picture of a group in the line" => (PictureFiles.InInlineGroup(Halves, blip), 20, 20),
            "Word tiles in the line" => (PictureFiles.FilledInline(Halves, blip, fill: tile), 20, 20),
            "Word tiles of a group in the line" => (PictureFiles.FilledInInlineGroup(Halves, blip, fill: tile), 20, 20),
            "Word text box" => (PictureFiles.Filled(Halves, blip, text: "E"), 50, 50),
            "Word text box of a group" => (PictureFiles.FilledInGroup(Halves, blip, text: "E"), 50, 50),
            "Word text box in the line" => (PictureFiles.FilledInline(Halves, blip, text: "E"), 20, 20),
            "Word text box of a group in the line" => (PictureFiles.FilledInInlineGroup(Halves, blip, text: "E"), 20, 20),
            // A slide has no margin, which the page these are set on has: 20 points of it above
            "slide's shape" => (PicturePainters.Document([.. PictureFiles.SlideFilled(Halves, blip)]), 50, 70),
            "slide's tiles" => (PicturePainters.Document([.. PictureFiles.SlideFilled(Halves, blip, fill: tile)]), 50, 70),
            "slide's cell" => (PicturePainters.Document([.. PictureFiles.SlideCell(Halves, blip)]), 0, 20),
            // Anchored to the margins of the page
            "sheet's picture" => (PicturePainters.Document([.. PictureFiles.SheetPicture(Halves, blip)]), 70, 70),
            "sheet's shape" => (PicturePainters.Document([.. PictureFiles.SheetShape(Halves, PictureFiles.Fill(blip))]), 70, 70),
            "sheet's tiles" => (PicturePainters.Document([.. PictureFiles.SheetShape(Halves, PictureFiles.Fill(blip, tile))]), 70, 70),
            "sheet's shape with text" => (PicturePainters.Document([.. PictureFiles.SheetShape(Halves, PictureFiles.Fill(blip), "E")]), 70, 70),
            _ => throw new ArgumentOutOfRangeException(nameof(carrier), carrier, null)
        };

    public static IEnumerable<string> Carriers() =>
    [
        "Word shape", "Word shape behind the text", "Word tiles", "Word group's shape", "Word group's shape behind the text",
        "Word shape in the line", "Word shape of a group in the line", "Word picture of a group in the line", "Word tiles in the line",
        "Word tiles of a group in the line", "Word text box", "Word text box of a group", "Word text box in the line",
        "Word text box of a group in the line", "slide's shape", "slide's tiles", "slide's cell", "sheet's picture", "sheet's shape",
        "sheet's tiles", "sheet's shape with text"
    ];

    [Test]
    [MethodDataSource(nameof(Carriers))]
    public async Task Every_painter_draws_the_fill_recoloured(string carrier)
    {
        // The key made clear and blue, 7% of the way up from 800000 to FFFF00, which is done to the picture's
        // own pixels; then the ramp alone, which is a filter's.
        await AssertHalves(carrier, clear + duotone, new(255, 255, 255), new(0x89, 0x12, 0));
        await AssertHalves(carrier, duotone, new(0xBB, 0x76, 0), new(0x89, 0x12, 0));

        // And through a page showing half: 891200 over white.
        await AssertHalves(carrier, duotone + half, new(0xDD, 0xBA, 0x80), new(0xC4, 0x88, 0x80));
    }

    static async Task AssertHalves(string carrier, string blip, Rgba32 left, Rgba32 right)
    {
        var (document, x, y) = Fill(carrier, blip);
        foreach (var (painter, page) in PicturePainters.Draw(document))
        {
            await AssertColor(page[x + 25, y + 30], left, $"{carrier} by {painter}");
            await AssertColor(page[x + 75, y + 30], right, $"{carrier} by {painter}");
        }
    }

    // A drawing in a group has no pixels of its own to change, and its colours take the effects instead.
    [Test]
    public async Task Every_painter_draws_a_group_s_drawing_recoloured()
    {
        const string svg = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 60"><rect width="50" height="60" fill="#C86432"/><rect x="50" width="50" height="60" fill="#0000FF"/></svg>""";
        var ramp = ImageColorMatrix.Duotone("800000", "FFFF00");
        foreach (var (recolor, opacity, left, right) in new (ImageRecolor?, double, Rgba32, Rgba32)[]
                 {
                     (ImageRecolor.For(new ImageColorChange("C86432", "C86432".WithOpacity(0)), ramp), 1, new(255, 255, 255), new(0x89, 0x12, 0)),
                     (ImageRecolor.For(ramp), 0.5, new(0xDD, 0xBA, 0x80), new(0xC4, 0x88, 0x80))
                 })
        {
            var document = PicturePainters.Document(
                new ParagraphElement
                {
                    Runs =
                    [
                        new()
                        {
                            Text = "",
                            Properties = new(),
                            InlineImageWidthPoints = 100,
                            InlineImageHeightPoints = 60,
                            InlineShapeGroup = new()
                            {
                                ChildExtentX = 100,
                                ChildExtentY = 60,
                                Shapes =
                                [
                                    new()
                                    {
                                        X = 0,
                                        Y = 0,
                                        Width = 100,
                                        Height = 60,
                                        Geometry = GroupShapeGeometry.Rectangle,
                                        ImageData = Encoding.UTF8.GetBytes(svg),
                                        ImageContentType = "image/svg+xml",
                                        ImageRecolor = recolor,
                                        ImageOpacity = opacity
                                    }
                                ]
                            }
                        }
                    ],
                    Properties = new()
                });
            foreach (var (painter, page) in PicturePainters.Draw(document))
            {
                await AssertColor(page[45, 50], left, painter);
                await AssertColor(page[95, 50], right, painter);
            }
        }
    }

    [Test]
    [MethodDataSource(nameof(Carriers))]
    public async Task The_html_has_the_fill_recoloured(string carrier)
    {
        var (baked, _, _) = Fill(carrier, clear + duotone);
        var picture = PicturePainters.Html(baked).Single();
        await Assert.That((int) picture[25, 30].A).IsEqualTo(0);
        await AssertColor(picture[75, 30], new(0x89, 0x12, 0), carrier);

        var (filtered, _, _) = Fill(carrier, duotone + half);
        var html = HtmlExporter.Export(filtered, new());
        await Assert.That(html).Contains($"base64,{Convert.ToBase64String(Halves)}");
        await Assert.That(html).Contains("filter: url(#morph-recolor-0)");
        await Assert.That(Regex.Count(html, "<feColorMatrix ")).IsEqualTo(1);
        await Assert.That(Regex.IsMatch(html, "opacity(=\"|: )0\\.5")).IsTrue();
    }

    static async Task AssertColor(Rgba32 actual, Rgba32 expected, string where)
    {
        var off = Math.Max(Math.Abs(actual.R - expected.R), Math.Max(Math.Abs(actual.G - expected.G), Math.Abs(actual.B - expected.B)));
        await Assert.That(off).IsLessThanOrEqualTo(3).Because($"{where} has {actual} for {expected}");
    }
}
