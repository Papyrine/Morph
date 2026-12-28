/// <summary>
/// The shadow a shape, a picture or a text box casts (<see cref="DrawingShadow"/>): what Word 16 draws of each was
/// read off a page of 28 (2026-12-28), and is drawn here by each painter, 72 dots to the inch, on a page of 300pt
/// whose text starts 20 in.
/// </summary>
public class DrawingShadowTests
{
    const string rectangle = """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";

    // Thrown 20pt to the right and 10 down
    const string cast = """<a:effectLst><a:outerShdw dist="283981" dir="1593898" algn="ctr" rotWithShape="0"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>""";

    static readonly Rgba32 white = new(255, 255, 255);
    static readonly Rgba32 red = new(255, 0, 0);

    static async Task Has(ParsedDocument document, params (int X, int Y, Rgba32 Color)[] expected)
    {
        foreach (var (painter, page) in PicturePainters.Draw(document))
        {
            foreach (var (x, y, color) in expected)
            {
                var drawn = page[x, y];
                var apart = Math.Max(Math.Abs(drawn.R - color.R), Math.Max(Math.Abs(drawn.G - color.G), Math.Abs(drawn.B - color.B)));
                await Assert.That(apart).IsLessThanOrEqualTo(4).Because($"{painter} at {x}, {y} drew {drawn}, not {color}");
            }
        }
    }

    // In a line of text, floating and in a group alike: the box is at 20, 20 or at 50, 50
    [Test]
    public async Task AFilledShape_CastsItsOutline()
    {
        var properties = rectangle + ShapeFiles.Solid("0000FF") + cast;
        (int, int, Rgba32)[] inLine = [(30, 25, new(0, 0, 255)), (130, 60, red), (100, 85, red), (130, 25, white), (30, 85, white)];

        await Has(PictureFiles.ShapeInline(properties), inLine);
        await Has(PictureFiles.ShapeInInlineGroup(properties), inLine);
        await Has(PictureFiles.Shape(properties), [.. inLine.Select(_ => (_.Item1 + 30, _.Item2 + 30, _.Item3))]);
    }

    // As far out as the line reaches
    [Test]
    public async Task ALine_CastsAsWell() =>
        await Has(
            PictureFiles.Shape($"""{rectangle}{ShapeFiles.Solid("0000FF")}<a:ln w="101600">{ShapeFiles.Solid("000000")}</a:ln>{cast}"""),
            (172, 90, red),
            (176, 90, white));

    // A fill half clear casts a shadow half as dark
    [Test]
    public async Task AFillHalfClear_CastsHalfAShadow() =>
        await Has(
            PictureFiles.Shape($"""{rectangle}<a:solidFill><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:solidFill>{cast}"""),
            (160, 90, new(255, 127, 127)),
            (160, 55, white));

    // A picture with a hole casts one with a hole
    [Test]
    public async Task APicture_CastsWhatItShows()
    {
        var picture = PicturePainters.Png(100, 60, (x, _) => x >= 80 && x < 90 ? new(0, 0, 0, 0) : new(0, 0, 255));

        await Has(
            PictureFiles.Inline(picture, properties: rectangle + cast),
            (118, 85, red),
            (138, 60, red),
            (125, 60, white),
            (30, 25, new(0, 0, 255)));
    }

    // Twice as large about its bottom right corner, which stays where it is
    [Test]
    public async Task AShadowThatGrows_IsHeldWhereItIsAligned() =>
        await Has(
            PictureFiles.Shape($"""{rectangle}{ShapeFiles.Solid("0000FF")}<a:effectLst><a:outerShdw sx="140000" sy="150000" algn="br" rotWithShape="0"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>"""),
            (15, 25, red),
            (8, 25, white),
            (15, 15, white),
            (100, 25, red),
            (152, 100, white),
            (100, 112, white));

    [Test]
    [Arguments(false, 0, 20, 10)]
    [Arguments(false, 90, 20, 10)]
    [Arguments(true, 0, 20, 10)]
    [Arguments(true, 90, -10, 20)]
    [Arguments(true, 180, -20, -10)]
    public async Task AShadow_IsThrownOneWayOrTurned(bool turns, double degrees, double across, double down)
    {
        var shadow = new DrawingShadow(20, 10, "FF0000")
        {
            Turns = turns
        };
        var thrown = shadow.Thrown(degrees, false, false);

        await Assert.That(thrown.X).IsEqualTo(across).Within(0.001);
        await Assert.That(thrown.Y).IsEqualTo(down).Within(0.001);
    }

    // With the drawing where it turns with it, and the same way on the page where it does not
    [Test]
    public async Task AMirroredDrawing_ThrowsItMirrored()
    {
        var turned = new DrawingShadow(20, 10, "FF0000");

        await Assert.That(turned.Thrown(0, true, false)).IsEqualTo((-20, 10));
        await Assert.That(turned.Within(0, true, false)).IsEqualTo((20, 10));

        var still = turned with
        {
            Turns = false
        };
        await Assert.That(still.Thrown(0, true, false)).IsEqualTo((20, 10));
        await Assert.That(still.Within(0, true, false)).IsEqualTo((-20, 10));
    }

    [Test]
    public async Task TheHtml_HasAShadowOfTheSameThrow()
    {
        var html = HtmlExporter.Export(PictureFiles.Shape($"{rectangle}{ShapeFiles.Solid("0000FF")}{cast}"), new() {EmitDocument = false});

        await Assert.That(html).Contains("filter: drop-shadow(20pt 10pt #ff0000)");
    }
}
