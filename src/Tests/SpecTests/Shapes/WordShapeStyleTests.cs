/// <summary>
/// What a Word shape in front of its text is drawn with where its own properties do not fill it: the line round
/// it, and what its <c>wps:style</c> gives (Word 16, 2026-12-24). It was not drawn at all.
/// </summary>
public class WordShapeStyleTests
{
    const string blue = "4472C4";
    const string red = "FF0000";
    const string noFill = "<a:noFill/>";
    const string noLine = "<a:ln><a:noFill/></a:ln>";
    const string line = """<a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>""";
    const string box = """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";

    static string Style(int lineIndex, int fillIndex) =>
        $"""<wps:style><a:lnRef idx="{lineIndex}"><a:srgbClr val="{red}"/></a:lnRef><a:fillRef idx="{fillIndex}"><a:srgbClr val="{blue}"/></a:fillRef><a:effectRef idx="0"/><a:fontRef idx="minor"/></wps:style>""";

    static IReadOnlyList<FloatingShapeElement> Shapes(string properties, string style) =>
        [.. ShapeFiles.ParseWordStyled(box + properties, style).Elements.OfType<FloatingShapeElement>()];

    [Test]
    [Arguments(noFill + line, "")]
    [Arguments(line, "")]
    public async Task A_line_alone_is_drawn(string properties, string style)
    {
        var shape = Shapes(properties, style).Single();

        await Assert.That(shape.HasFill).IsFalse();
        await Assert.That(shape.LineColorHex).IsEqualTo(red);
        await Assert.That(shape.LineWidthPoints).IsEqualTo(2);
    }

    // Index 0 is no fill and no line, whatever colour goes with it, and the shape's own word for none stands
    // before its style's
    [Test]
    [Arguments("", 1, 1, blue, red)]
    [Arguments("", 0, 1, blue, null)]
    [Arguments("", 1, 0, null, red)]
    [Arguments(noFill, 1, 1, null, red)]
    [Arguments(noLine, 1, 1, blue, null)]
    public async Task A_style_fills_and_strokes(string properties, int lineIndex, int fillIndex, string? fill, string? stroke)
    {
        var shape = Shapes(properties, Style(lineIndex, fillIndex)).Single();

        await Assert.That(shape.FillColorHex).IsEqualTo(fill);
        await Assert.That(shape.LineColorHex).IsEqualTo(stroke);
    }

    [Test]
    [Arguments("", 0, 0)]
    [Arguments(noFill, 0, 1)]
    [Arguments(noFill + noLine, 1, 1)]
    public async Task A_shape_of_neither_is_not_drawn(string properties, int lineIndex, int fillIndex) =>
        await Assert.That(Shapes(properties, Style(lineIndex, fillIndex))).IsEmpty();

    // Behind the text it is read by a parser of its own
    [Test]
    [Arguments(1, blue)]
    [Arguments(0, null)]
    public async Task A_shape_behind_the_text_is_filled_alike(int fillIndex, string? fill)
    {
        var shape = ShapeFiles.ParseWordStyled(box, Style(1, fillIndex), behind: true).Elements.OfType<FloatingShapeElement>().Single();

        await Assert.That(shape.FillColorHex).IsEqualTo(fill);
        await Assert.That(shape.LineColorHex).IsEqualTo(red);
    }
}
