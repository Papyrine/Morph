using SkiaSharp;
using static ChartXml;

/// <summary>
/// A 3-D bubble (<c>c:bubble3D</c>) as the lit sphere PowerPoint 16 draws, read off the pixels of its pictures of
/// spheres 427 across (2026-12-25). It had been a circle with a gradient from its top left to its lower right.
/// </summary>
public class ChartSphereTests
{
    const string legend = "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>";

    // Where on the sphere the shades are read, from -1 at its left and foot to 1: its middle, its brightest place, all
    // round it, the fainter light below its middle and the rim lit from behind
    const string places = "0,0 -0.15,0.35 -0.6,0.6 0,0.9 0.6,0.6 0.5,0 0.9,0 0.6,-0.6 0.15,-0.45 0,-0.95 -0.65,-0.65 -0.85,0";

    static string Bubbles(string sizes, string fill, string threeD = "1", string points = "")
    {
        var along = string.Join(' ', Enumerable.Range(1, sizes.Split(' ').Length));
        return Space(
            $"""
             <c:bubbleChart><c:varyColors val="0"/>
               <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>S</c:v></c:tx>{Properties(fill)}{points}
                 <c:xVal><c:numLit>{Cache(along)}</c:numLit></c:xVal>
                 <c:yVal><c:numLit>{Cache(along)}</c:numLit></c:yVal>
                 <c:bubbleSize><c:numLit>{Cache(sizes)}</c:numLit></c:bubbleSize>
                 <c:bubble3D val="{threeD}"/>
               </c:ser>
               <c:bubbleScale val="300"/><c:axId val="1"/><c:axId val="2"/>
             </c:bubbleChart>
             """,
            ValueAxis("", id: "1", position: "b") + ValueAxis(""),
            legend);
    }

    [Test]
    [Arguments("808080", 100, "8B8B8B E2E2E2 878787 818181 585858 686868 252525 393939 828282 979797 838383 5B5B5B")]
    [Arguments("000000", 100, "050505 565656 000000 000000 000000 000000 000000 000000 232323 353535 3B3B3B 010101")]
    [Arguments("FFFFFF", 100, "FFFFFF FFFFFF FFFFFF FFFFFF AEAEAE CFCFCF 474747 737373 E2E2E2 F8F8F8 CACACA B5B5B5")]
    [Arguments("4472C4", 100, "4B7BD1 A0D4FF 4777CE 4574C7 2E4E86 375C9E 132138 1E3358 5678B6 688BCB 617BAA 30518A")]
    [Arguments("FF0000", 100, "FF0505 FF5656 FF0000 FF0000 AE0000 CF0000 470000 730000 E22323 F83535 CA3B3B B50101")]
    // Over white: the light it mirrors is as bright as if it were solid
    [Arguments("808080", 50, "C6C6C6 FFFFFF C2C2C2 C0C0C0 AAAAAA B2B2B2 909090 9B9B9B D2D2D2 E5E5E5 DEDEDE ACACAC")]
    public async Task ItsShades(string color, int opacity, string shades)
    {
        var fill = $"<a:solidFill><a:srgbClr val=\"{color}\"><a:alpha val=\"{opacity * 1000}\"/></a:srgbClr></a:solidFill>";
        var sphere = Draw(Bubbles("1", fill), 840, 460).Shapes.MaxBy(_ => _.Width)!;
        await Assert.That(sphere.Shape.ImageOpacity).IsEqualTo(opacity / 100.0);
        using var picture = SKBitmap.Decode(sphere.Shape.ImageData);

        var measured = shades.Split(' ');
        foreach (var (place, index) in places.Split(' ').Select((place, index) => (place.Split(','), index)))
        {
            var (across, up) = (double.Parse(place[0], CultureInfo.InvariantCulture), double.Parse(place[1], CultureInfo.InvariantCulture));
            var pixel = picture.GetPixel((int) ((across + 1) / 2 * picture.Width), (int) ((1 - up) / 2 * picture.Height));
            var expected = SKColor.Parse(measured[index]);
            foreach (var (drawn, seen) in new[] {(pixel.Red, expected.Red), (pixel.Green, expected.Green), (pixel.Blue, expected.Blue)})
            {
                var shown = 255 + (drawn - 255) * sphere.Shape.ImageOpacity;
                await Assert.That(shown).IsEqualTo(seen).Within(6).Because($"{color} at {place[0]},{place[1]}");
            }
        }
    }

    // The legend has a small one, and those of one colour and about one size share a picture
    [Test]
    public async Task ItsKey_IsASphereToo()
    {
        var drawn = Draw(Bubbles("100 90 1", Solid("4472C4"))).Shapes;
        await Assert.That(string.Join(' ', drawn.Select(_ => Side(_)))).IsEqualTo("32 128 128 32");
        await Assert.That(drawn[1].Shape.ImageData).IsSameReferenceAs(drawn[2].Shape.ImageData);
        await Assert.That(drawn[0].Shape.ImageData).IsSameReferenceAs(drawn[3].Shape.ImageData);
    }

    [Test]
    public async Task AFlatBubble_IsNotOne() =>
        await Assert.That(Draw(Bubbles("1 2", Solid("4472C4"), "0")).Shapes).All(_ => _.Shape is {ImageData: null, FillColorHex: "4472C4"});

    // Each colour of a sphere is a picture of its own, so a file with one for each of its points could ask for any
    // number. They come to two million pixels, and the rest are flat.
    [Test]
    public async Task AChartOfManyColours_DrawsTheRestFlat()
    {
        var points = string.Concat(Enumerable.Range(0, 400).Select(_ => $"<c:dPt><c:idx val=\"{_}\"/><c:bubble3D val=\"1\"/>{Properties(Solid((_ + 1).ToString("X6")))}</c:dPt>"));
        var drawn = Draw(Bubbles(string.Join(' ', Enumerable.Repeat(1, 400)), Solid("4472C4"), points: points)).Shapes;

        await Assert.That(drawn.Count(_ => _.Width > 100)).IsEqualTo(400);
        await Assert.That(drawn.Where(_ => _.Shape.ImageData != null).Sum(_ => Side(_) * Side(_))).IsBetween(2_000_000, 1 << 21);
        await Assert.That(drawn).All(_ => _.Shape.FillColorHex != null);
    }

    [Test]
    public async Task EveryPainter_DrawsIt()
    {
        const int dpi = 144;
        var space = Bubbles("1", Solid("4472C4"));
        var sphere = Draw(space, 300, 300).Shapes.MaxBy(_ => _.Width)!;
        var document = new ParsedDocument
        {
            PageSettings = new()
            {
                WidthPoints = 300,
                HeightPoints = 300,
                MarginTop = 0,
                MarginBottom = 0,
                MarginLeft = 0,
                MarginRight = 0
            },
            Elements =
            [
                new FloatingChartElement
                {
                    Chart = Read(space),
                    WidthPoints = 300,
                    HeightPoints = 300,
                    VerticalAnchor = VerticalAnchor.Page
                },
                new ParagraphElement
                {
                    Runs = [],
                    Properties = new()
                }
            ]
        };

        foreach (var (painter, page) in ShapePainters.Draw(document, dpi))
        {
            using (page)
            {
                foreach (var (across, up, shade) in new[] {(0, 0, "4B7BD1"), (-0.15, 0.35, "A0D4FF"), (0.5, 0, "375C9E"), (0.6, -0.6, "1E3358"), (-0.65, -0.65, "617BAA")})
                {
                    var pixel = page.GetPixel(
                        (int) ((sphere.X + (across + 1) / 2 * sphere.Width) * dpi / 72),
                        (int) ((sphere.Y + (1 - up) / 2 * sphere.Height) * dpi / 72));
                    var expected = SKColor.Parse(shade);
                    var apart = new[] {pixel.Red - expected.Red, pixel.Green - expected.Green, pixel.Blue - expected.Blue}.Max(Math.Abs);
                    await Assert.That(apart).IsLessThan(9).Because($"{painter} at {across},{up}: {pixel}");
                }
            }
        }

        // The browser's page has it and its key, each a picture cut to its circle
        await Assert.That(ShapePainters.SvgPage(document).Images.Count).IsEqualTo(2);
    }

    // Three bubbles and a key, on the second slide. Without a document's pictures they are still bubbles.
    [Test]
    [Arguments(true, 4, 4)]
    [Arguments(false, 0, 8)]
    public async Task InHtml(bool pictures, int spheres, int flat)
    {
        var html = PowerPointConverter.ConvertToHtml(
            new MemoryStream(ChartPackage.Change("powerpoint/chart-bubble/input.pptx", _ => _)),
            new()
            {
                EmbedImagesAsBase64 = pictures
            });

        await Assert.That(Regex.Matches(html, "<image href=\"data:image/png;base64,[^\"]+\"[^>]* opacity=\"0.75\"").Count).IsEqualTo(spheres);
        await Assert.That(Regex.Matches(html, "<path [^>]* fill=\"#4472c4\" fill-opacity=\"0.75\"").Count).IsEqualTo(flat);
    }

    static int Side(PlacedShape sphere)
    {
        using var picture = SKBitmap.Decode(sphere.Shape.ImageData);
        return picture.Width;
    }
}
