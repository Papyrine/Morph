/// <summary>
/// A picture of a group in a line of text (<c>pic:pic</c> in a <c>wpg:wgp</c>) that is turned, mirrored or cut to
/// an outline, which Word 16 draws there as it does in a group that floats (2026-12-25).
/// </summary>
public class InlineGroupPictureTests
{
    static readonly Rgba32 red = new(255, 0, 0);
    static readonly Rgba32 blue = new(0, 0, 255);
    static readonly Rgba32 white = new(255, 255, 255);

    // Red on the left and blue on the right
    static byte[] Halves { get; } = PicturePainters.Png(20, 12, (x, _) => x < 10 ? red : blue);

    // 100 by 60 points in the corner of the margins, 20 in: its middle is at 70, 50
    static ParsedDocument Document(string geometry = "rect", int turn = 0, string mirror = "", string properties = "") =>
        PictureFiles.InInlineGroup(Halves, properties: properties, frame: PictureFiles.Box(0, 0, 100, 60, geometry, turn).Replace("<a:xfrm ", $"<a:xfrm {mirror} "));

    static async Task AssertPixels(ParsedDocument document, params (int X, int Y, Rgba32 Color)[] pixels)
    {
        foreach (var (painter, page) in PicturePainters.Draw(document))
        {
            foreach (var (x, y, color) in pixels)
            {
                await Assert.That(page[x, y]).IsEqualTo(color).Because($"{painter} at {x}, {y}");
            }
        }
    }

    [Test]
    public Task A_turned_one_is_turned_about_its_middle() =>
        AssertPixels(Document(turn: 90), (70, 10, red), (70, 40, red), (70, 60, blue), (70, 90, blue), (30, 50, white), (110, 50, white));

    [Test]
    public async Task A_mirrored_one_is_mirrored()
    {
        await AssertPixels(Document(mirror: "flipH=\"1\""), (30, 50, blue), (110, 50, red));
        await AssertPixels(Document(turn: 90, mirror: "flipH=\"1\""), (70, 10, blue), (70, 90, red), (30, 50, white));
    }

    [Test]
    public Task One_with_an_outline_is_cut_to_it() =>
        AssertPixels(Document("hexagon"), (22, 23, white), (117, 77, white), (25, 50, red), (60, 23, red), (110, 50, blue));

    // Its line lies round it and covers none of it
    [Test]
    public async Task Its_line_lies_round_the_outline()
    {
        const string line = """<a:ln w="50800"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>""";
        Rgba32 green = new(0, 255, 0);
        await AssertPixels(Document("hexagon", properties: line), (60, 18, green), (60, 22, red), (110, 50, blue));
        await AssertPixels(Document("hexagon", 180, properties: line), (80, 18, green), (80, 22, red), (30, 50, blue));
    }

    [Test]
    public async Task The_html_has_it_so()
    {
        var html = HtmlExporter.Export(Document("hexagon", 30, "flipH=\"1\"", """<a:ln w="50800"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>"""), new() {EmitDocument = false});
        await Assert.That(html).Contains("clip-path").And.Contains("rotate(30").And.Contains("scale(-1").And.Contains("data:image/png")
            .And.Contains("<title>A &lt;b&gt; picture</title>");

        // The line first, and half a point wider, since the picture covers that much of it (CutPictureLine)
        await Assert.That(html.IndexOf("stroke-width=\"4.5\"", StringComparison.Ordinal)).IsGreaterThan(0).And.IsLessThan(html.IndexOf("<image", StringComparison.Ordinal));
    }

    [Test]
    public async Task The_text_exports_have_it()
    {
        var document = Document(turn: 90);
        await Assert.That(document.Elements.OfType<ParagraphElement>().First().Runs.Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!.HoldsPicture).IsTrue();
        await Assert.That(MarkdownExporter.Export(document)).Contains("data:image/png");
    }
}
