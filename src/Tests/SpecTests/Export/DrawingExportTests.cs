using static TextBoxProbe;

/// <summary>
/// What the HTML and Markdown exports make of drawings: the room one takes in its line, how a picture is cut and
/// lined, and the text of a box that floats in a table's cell.
/// </summary>
public class DrawingExportTests
{
    static readonly string red = Solid("FF0000");

    static readonly byte[] picture = PicturePainters.Png(10, 6, (_, _) => new(0, 0, 255));

    static string Html(string body) =>
        HtmlExporter.Export(Parse(body, mode: 15), new() {EmitDocument = false});

    static string PictureHtml(string geometry, string line = "", bool isFloating = false)
    {
        var frame = $"""<a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="762000"/></a:xfrm>{geometry}""";
        return HtmlExporter.Export(
            isFloating ? PictureFiles.Floating(picture, frame: frame, properties: line) : PictureFiles.Inline(picture, frame: frame, properties: line),
            new() {EmitDocument = false});
    }

    static string Preset(string name) =>
        $"""<a:prstGeom prst="{name}"><a:avLst/></a:prstGeom>""";

    static string Outline(string content, string attributes = "") =>
        $"""<a:ln w="101600" {attributes}>{ShapeFiles.Solid("000000")}{content}</a:ln>""";

    // A shape and a picture keep the room of their effects round them in the line, and a group has it in its box
    [Test]
    public async Task ADrawingInALine_HasTheRoomOfItsEffectsRoundIt()
    {
        (double, double, double, double) edges = (5, 6, 7, 8);
        foreach (var drawing in new[]
                 {
                     InLine(Shape(null, 100, 40, red), 100, 40, edges),
                     InLine(PictureOf(100, 40), 100, 40, edges)
                 })
        {
            await Assert.That(Html(Paragraph(Run("beside ") + drawing))).Contains("margin: 6pt 7pt 8pt 5pt");
        }

        await Assert.That(Html(Paragraph(Run("beside ") + InLine(Shape(null, 100, 40, red), 100, 40)))).DoesNotContain("margin: 6pt");
        await Assert.That(Html(Paragraph(Run("beside ") + InLine(Group(Shape(null, 100, 40, red), 100, 40), 100, 40, edges)))).Contains(
            "<svg width=\"149\" height=\"72\" viewBox=\"0 0 1422400 685800\"");
    }

    // Its box turned with it: as wide in the line as it is tall
    [Test]
    public async Task ADrawingOnItsSide_TakesItsHeightOfTheLine()
    {
        const string turn = """rot="5400000" """;

        await Assert.That(Html(Paragraph(Run("beside ") + InLine(Shape(null, 100, 40, red, turn: turn), 100, 40)))).Contains("margin: 30pt -30pt");
        await Assert.That(Html(Paragraph(Run("beside ") + InLine(PictureOf(100, 40).Replace("<a:xfrm>", $"<a:xfrm {turn}>"), 100, 40)))).Contains("margin: 30pt -30pt");
    }

    // A polygon cuts a line off with the picture, and an outline has square corners and no dashes: such a picture is
    // drawn, and any other is an img
    [Test]
    [Arguments("rect", "", false)]
    [Arguments("rect", "<a:miter lim=\"800000\"/>", false)]
    [Arguments("rect", "<a:round/>", true)]
    [Arguments("rect", "<a:prstDash val=\"dash\"/><a:miter lim=\"800000\"/>", true)]
    [Arguments("triangle", "", false)]
    [Arguments("triangle", "<a:miter lim=\"800000\"/>", true)]
    [Arguments("ellipse", "<a:round/>", false)]
    public async Task APictureAnImageCannotShow_IsDrawn(string geometry, string line, bool isDrawn)
    {
        foreach (var isFloating in new[] {false, true})
        {
            var html = PictureHtml(Preset(geometry), line == "" ? "" : Outline(line), isFloating);

            await Assert.That(html.Contains("<img")).IsEqualTo(!isDrawn);
            await Assert.That(html.Contains("<svg")).IsEqualTo(isDrawn);
        }
    }

    [Test]
    [Arguments("<a:round/>", "", "stroke-linejoin=\"round\"")]
    [Arguments("<a:prstDash val=\"sysDot\"/><a:round/>", "cap=\"rnd\"", "stroke-linecap=\"round\"")]
    [Arguments("<a:prstDash val=\"dash\"/><a:round/>", "", "stroke-dasharray=\"32 24\"")]
    public async Task ALineRoundADrawnPicture_HasItsJoinsAndDashes(string line, string attributes, string expected) =>
        await Assert.That(PictureHtml(Preset("triangle"), Outline(line, attributes))).Contains(expected);

    // A shape that clips what it shows to each of its paths, as much lighter or darker as each is
    [Test]
    public async Task APictureCutToShadedPaths_IsClippedToEach()
    {
        var html = PictureHtml(Preset("can"));

        await Assert.That(Regex.Matches(html, "<clipPath ").Count).IsEqualTo(2);
        await Assert.That(html).Contains("filter: url(#morph-recolor-");
    }

    // A box that floats in a cell is part of what the cell holds
    [Test]
    public async Task TheTextOfABoxInACell_IsInTheMarkdown()
    {
        var body = Table(Paragraph(Run("beside") + Box(Text("in the box"), look: red)));
        var markdown = MarkdownExporter.Export(Parse(body, mode: 15), new());

        await Assert.That(markdown).Contains("in the box");
        await Assert.That(markdown).Contains("beside");
    }

    // And one with nothing else in it is not an empty one
    [Test]
    public async Task ACellWithABoxAlone_IsNotEmpty()
    {
        var body = Table(Paragraph(Box(Text("in the box"), look: red)));

        await Assert.That(MarkdownExporter.Export(Parse(body, mode: 15), new())).Contains("in the box");
    }
}
