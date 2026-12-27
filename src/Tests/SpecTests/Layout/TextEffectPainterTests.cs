using SkiaSharp;

/// <summary>
/// Hollow text (<c>w:outline</c>) and a run's shadow (<c>w14:shadow</c>) as each painter draws them, held to what
/// Word 16 draws (<c>_probe_outline</c> and <c>_probe_shadow</c>, read off its XPS, 2026-12-27). Morph filled
/// hollow text in, and stood every shadow the whole of its distance from the text.
/// </summary>
public class TextEffectPainterTests
{
    const int dpi = 288;
    const double perPoint = dpi / 72d;

    // One capital I, a plain upright bar, on a page that is a little larger
    static ParsedDocument Letter(double size, string effect) =>
        RawDocx.Parse(RawDocx.Build(
            $"""
             <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="0000FF"/><w:sz w:val="{size * 2}"/>{effect}</w:rPr><w:t>I</w:t></w:r></w:p>
             <w:sectPr><w:pgSz w:w="4000" w:h="4000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>
             """));

    // The stretches of colour across the page at the height of the letter's middle, in pixels
    static List<(SKColor Color, int From, int To)> Across(SKBitmap page)
    {
        var rows = Enumerable.Range(0, page.Height).Where(row => Enumerable.Range(0, page.Width).Any(_ => IsInk(page.GetPixel(_, row)))).ToList();
        var middle = (rows[0] + rows[^1]) / 2;
        var stretches = new List<(SKColor Color, int From, int To)>();
        for (var x = 0; x < page.Width; x++)
        {
            var color = page.GetPixel(x, middle);
            if (!IsInk(color))
            {
                continue;
            }

            if (stretches.Count > 0 &&
                stretches[^1].To == x &&
                IsRed(stretches[^1].Color) == IsRed(color))
            {
                stretches[^1] = stretches[^1] with
                {
                    To = x + 1
                };
                continue;
            }

            stretches.Add((color, x, x + 1));
        }

        return stretches;

        static bool IsInk(SKColor color) =>
            color.Red < 128 || color.Green < 128 || color.Blue < 128;
    }

    static bool IsRed(SKColor color) =>
        color.Red > color.Blue;

    /// <summary>A line of 0.6pt round each letter in the text's colour, whatever its size, with the paper inside.</summary>
    [Test]
    [Arguments(96)]
    [Arguments(48)]
    public async Task HollowText_IsItsOutlineAlone(double size)
    {
        foreach (var (painter, page) in ShapePainters.Draw(Letter(size, "<w:outline/>"), dpi))
        {
            using var _ = page;
            var stretches = Across(page);

            await Assert.That(stretches.Count).IsEqualTo(2).Because(painter);
            foreach (var (color, from, to) in stretches)
            {
                await Assert.That(color.Blue).IsGreaterThan(color.Red).Because(painter);
                await Assert.That((to - from) / perPoint).IsEqualTo(TextEffectGeometry.HollowStrokePoints).Within(0.3).Because(painter);
            }
        }

        foreach (var (painter, page) in ShapePainters.Draw(Letter(size, ""), dpi))
        {
            using var _ = page;
            await Assert.That(Across(page).Count).IsEqualTo(1).Because(painter);
        }
    }

    [Test]
    public async Task HollowText_IsItsOutlineAlone_InSvg()
    {
        var hollow = TextElements(Letter(48, "<w:outline/>")).Single();

        await Assert.That(hollow).Contains("fill=\"none\"");
        await Assert.That(hollow).Contains("stroke=\"#0000ff\"");
        await Assert.That(TextElements(Letter(48, "")).Single()).DoesNotContain("stroke");
    }

    static List<string> TextElements(ParsedDocument document) =>
        [.. Regex.Matches(ShapePainters.Svg(document), "<text [^>]*>").Select(_ => _.Value)];

    /// <summary>
    /// The distance a shadow declares is what it has at 72pt; Word draws it nearer smaller text, and further from
    /// larger. What is expected here is how far Word drew it of that distance, at each size.
    /// </summary>
    [Test]
    [Arguments(8, 0.23)]
    [Arguments(12, 0.30)]
    [Arguments(28, 0.52)]
    [Arguments(56, 0.84)]
    [Arguments(72, 0.99)]
    [Arguments(96, 1.21)]
    [Arguments(144, 1.59)]
    public async Task AShadowStandsOffByTheTextsSize(double size, double share)
    {
        var shadow = new TextShadow
        {
            ColorHex = "FF0000",
            DistancePoints = 24,
            DirectionDegrees = 0,
            BlurPoints = 0,
            AlphaPercent = 100
        };

        await Assert.That(TextEffectGeometry.ShadowOffset(shadow, size).X / 24).IsEqualTo(share).Within(0.015);
        await Assert.That(TextEffectGeometry.ShadowOffset(shadow, size).Y).IsEqualTo(0).Within(0.001);

        var (x, y) = TextEffectGeometry.ShadowOffset(
            shadow with
            {
                DirectionDegrees = 90
            },
            size);

        await Assert.That(x).IsEqualTo(0).Within(0.001);
        await Assert.That(y / 24).IsEqualTo(share).Within(0.015);
    }

    const string shadowRight = """<w14:shadow w14:blurRad="0" w14:dist="152400" w14:dir="0" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="none"><w14:srgbClr w14:val="FF0000"/></w14:shadow>""";

    [Test]
    [Arguments(28)]
    [Arguments(96)]
    public async Task EachPainterDrawsTheShadowThere(double size)
    {
        var expected = 12 * Math.Pow(size / 72, 2 / 3d);
        foreach (var (painter, page) in ShapePainters.Draw(Letter(size, shadowRight), dpi))
        {
            using var _ = page;
            var stretches = Across(page);
            var text = stretches.First(stretch => !IsRed(stretch.Color));
            var shadow = stretches.Last(stretch => IsRed(stretch.Color));

            await Assert.That((shadow.To - text.To) / perPoint).IsEqualTo(expected).Within(0.4).Because(painter);
        }

        var starts = TextElements(Letter(size, shadowRight)).Select(_ => double.Parse(Regex.Match(_, " x=\"([-0-9.]+)").Groups[1].Value, CultureInfo.InvariantCulture)).ToList();
        await Assert.That(starts.Max() - starts.Min()).IsEqualTo(expected).Within(0.4);
    }
}
