using static ChartXml;

/// <summary>
/// Bars under their axis, which are inverted unless <c>c:invertIfNegative</c> is 0: PowerPoint 16, Word 16 and Excel
/// 16 all take one that says nothing so (2026-12-27, 31 charts drawn by each).
/// </summary>
public class ChartInvertedTests
{
    const string outline = "<a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln>";

    const string other = "<c:extLst><c:ext uri=\"{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\"><c14:invertSolidFillFmt><c14:spPr><a:solidFill><a:srgbClr val=\"00B050\"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext></c:extLst>";

    static readonly string red = Solid("FF0000");

    static string Look(PlacedShape bar) =>
        string.Create(CultureInfo.InvariantCulture, $"{bar.Shape.FillColorHex ?? "none"} {bar.Shape.LineColorHex ?? "none"} {bar.Shape.LineWidthPoints ?? 0}");

    // A column up and one down
    static List<PlacedShape> Drawn(string extra, string? look = null, string after = "") =>
        [.. Draw(Space(Bars(Series(0, "1 -1", extra, look ?? red, after: after)), CategoryAxis() + ValueAxis("<c:max val=\"2\"/><c:min val=\"-2\"/>"))).Shapes];

    [Test]
    [Arguments("", "", "FFFFFF 000000 0.75")]
    [Arguments("<c:invertIfNegative/>", "", "FFFFFF 000000 0.75")]
    [Arguments("<c:invertIfNegative val=\"1\"/>", "", "FFFFFF 000000 0.75")]
    [Arguments("<c:invertIfNegative val=\"0\"/>", "", "FF0000 none 0")]
    [Arguments("", outline, "FFFFFF 0000FF 2")]
    [Arguments("<c:invertIfNegative val=\"0\"/>", outline, "FF0000 0000FF 2")]
    public async Task AColour_TurnsWhite(string inverts, string line, string expected)
    {
        var bars = Drawn(inverts, red + line);

        await Assert.That(bars.Count).IsEqualTo(2);
        await Assert.That(bars[0].Shape.FillColorHex).IsEqualTo("FF0000");
        await Assert.That(Look(bars[1])).IsEqualTo(expected);
    }

    // Or the colour the file has for it, and then it is not outlined
    [Test]
    [Arguments("", "00B050 none 0")]
    [Arguments("<c:invertIfNegative val=\"0\"/>", "FF0000 none 0")]
    public async Task AColour_TurnsToItsOwn(string inverts, string expected) =>
        await Assert.That(Look(Drawn(inverts, after: other)[1])).IsEqualTo(expected);

    // One with no fill has none still, and no outline of its own
    [Test]
    public async Task NoFill_IsLeftAlone() =>
        await Assert.That(Drawn("", NoFill).Count).IsEqualTo(0);

    [Test]
    public async Task AGradient_RunsTheOtherWay()
    {
        const string gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"30000\"><a:srgbClr val=\"00FF00\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>";
        var bars = Drawn("", gradient);

        static string Stops(PlacedShape bar) =>
            string.Join(' ', bar.Shape.Gradient!.Stops!.Select(_ => $"{_.ColorHex}@{_.Position:0.0}"));

        await Assert.That(Stops(bars[0])).IsEqualTo("FF0000@0.0 00FF00@0.3 0000FF@1.0");
        await Assert.That(Stops(bars[1])).IsEqualTo("0000FF@0.0 00FF00@0.7 FF0000@1.0");
        await Assert.That(bars[1].Shape.LineColorHex).IsNull();
    }

    [Test]
    public async Task APattern_ChangesItsColoursOver()
    {
        const string pattern = "<a:pattFill prst=\"dkUpDiag\"><a:fgClr><a:srgbClr val=\"FF0000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFF00\"/></a:bgClr></a:pattFill>";
        var bars = Drawn("", pattern);

        await Assert.That((bars[0].Shape.Pattern!.ForeColorHex, bars[0].Shape.Pattern!.BackColorHex)).IsEqualTo(("FF0000", "FFFF00"));
        await Assert.That((bars[1].Shape.Pattern!.ForeColorHex, bars[1].Shape.Pattern!.BackColorHex)).IsEqualTo(("FFFF00", "FF0000"));
    }

    // A point goes by its own flag, and one that is there without it is inverted whatever its series says
    [Test]
    [Arguments("<c:invertIfNegative val=\"0\"/>", "<c:invertIfNegative val=\"1\"/>", "FFFFFF 000000 0.75")]
    [Arguments("<c:invertIfNegative val=\"1\"/>", "<c:invertIfNegative val=\"0\"/>", "FF0000 none 0")]
    [Arguments("<c:invertIfNegative val=\"0\"/>", "", "FFFFFF 000000 0.75")]
    public async Task APoint_GoesByItsOwn(string series, string point, string expected) =>
        await Assert.That(Look(Drawn($"{series}<c:dPt><c:idx val=\"1\"/>{point}</c:dPt>")[1])).IsEqualTo(expected);

    // In a 3-D chart as well, where white is lit as any colour is
    [Test]
    [Arguments("", 0)]
    [Arguments("<c:invertIfNegative val=\"0\"/>", 3)]
    public async Task InThreeDimensions(string inverts, int faces)
    {
        var bars = Bars(Series(0, "-1", inverts, red)).Replace("barChart", "bar3DChart");
        var drawing = Draw(Space(bars, CategoryAxis() + ValueAxis("<c:max val=\"2\"/><c:min val=\"-2\"/>"), view: "<c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/></c:view3D>"));

        await Assert.That(drawing.Shapes.Count(_ => _.Shape.FillColorHex is { } fill && fill.EndsWith("0000", StringComparison.Ordinal))).IsEqualTo(faces);
    }

    // What is under the axis of an area or a line is as the rest of it
    [Test]
    public async Task ALine_IsNot()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "-1 -2")), CategoryAxis() + ValueAxis("<c:max val=\"2\"/><c:min val=\"-2\"/>")));

        await Assert.That(drawing.Strokes(Colors[0]).Count).IsEqualTo(1);
    }

    // The legend of a chart whose points are listed has their looks
    [Test]
    public async Task ALegendsKeys_GoWithTheirPoints()
    {
        const string legend = "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>";
        var bars = Bars(Series(0, "1 -1", properties: red, categories: Categories(["Up", "Down"]))).Replace("<c:varyColors val=\"0\"/>", "<c:varyColors val=\"1\"/>");
        var keys = Draw(Space(bars, CategoryAxis() + ValueAxis("<c:max val=\"2\"/><c:min val=\"-2\"/>"), legend)).Shapes.TakeLast(2).ToList();

        await Assert.That(string.Join(", ", keys.Select(Look))).IsEqualTo("FF0000 none 0, FFFFFF 000000 0.75");
    }
}
