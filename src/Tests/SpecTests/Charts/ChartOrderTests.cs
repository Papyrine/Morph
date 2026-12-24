using static ChartXml;

/// <summary>
/// Which of a chart's plots and axes are drawn over which. PowerPoint 16 exported the same charts (2026-12-25) with
/// their areas first, then their bars, the axes and the lines over those, however the file lists the plots and
/// whichever axis each is on.
/// </summary>
public class ChartOrderTests
{
    // An axis with a line in a colour
    static string Lined(string color) =>
        $"<c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:spPr><a:ln w=\"9525\">{Solid(color)}</a:ln></c:spPr>";

    // The colours of a chart in the order they are drawn, each once
    static string Order(string plots, bool second = false)
    {
        var axes = CategoryAxis(extra: Lined("CA0000")) + ValueAxis(extra: Lined("00CA00"));
        if (second)
        {
            axes += ValueAxis(extra: Lined("0000CA"), id: "3", position: "r")
                .Replace("<c:crossAx val=\"1\"/>", "<c:crossAx val=\"1\"/><c:crosses val=\"max\"/>");
        }

        return string.Join(' ', Draw(Space(plots, axes))
            .Shapes
            .Select(_ => _.Shape.FillColorHex ?? _.Shape.LineColorHex)
            .Distinct());
    }

    static string Plot(string kind, int index)
    {
        const string points = "3 1 2";
        return kind switch
        {
            "area" => Areas(Series(index, points)),
            "bar" => Bars(Series(index, points)),
            _ => Lines(LineSeries(index, points, "<c:marker><c:symbol val=\"none\"/></c:marker>"))
        };
    }

    [Test]
    [Arguments("bar", "FF0000 00CA00 CA0000")]
    [Arguments("area", "FF0000 00CA00 CA0000")]
    [Arguments("line", "00CA00 CA0000 FF0000")]
    [Arguments("bar line", "FF0000 00CA00 CA0000 00FF00")]
    [Arguments("line bar", "00FF00 00CA00 CA0000 FF0000")]
    [Arguments("bar area", "00FF00 FF0000 00CA00 CA0000")]
    [Arguments("area bar", "FF0000 00FF00 00CA00 CA0000")]
    [Arguments("line area", "00FF00 00CA00 CA0000 FF0000")]
    [Arguments("line bar area", "0000FF 00FF00 00CA00 CA0000 FF0000")]
    public async Task AreasThenBarsThenAxesThenLines(string kinds, string expected) =>
        await Assert.That(Order(string.Concat(kinds.Split(' ').Select(Plot)))).IsEqualTo(expected);

    [Test]
    [Arguments("line bar", "00FF00 0000CA 00CA00 CA0000 FF0000")]
    [Arguments("bar area", "00FF00 FF0000 0000CA 00CA00 CA0000")]
    [Arguments("bar line", "FF0000 0000CA 00CA00 CA0000 00FF00")]
    public async Task TheSecondAxis_ChangesNoneOfIt(string kinds, string expected)
    {
        var plots = kinds.Split(' ').Select(Plot).ToList();
        plots[1] = plots[1].Replace("<c:axId val=\"2\"/>", "<c:axId val=\"3\"/>");
        await Assert.That(Order(string.Concat(plots), true)).IsEqualTo(expected);
    }

    [Test]
    public async Task ScatteredLines_AreOverTheAxes()
    {
        var axes = ValueAxis(extra: Lined("CA0000"), id: "1", position: "b") + ValueAxis(extra: Lined("00CA00"));
        var drawing = Draw(Space(Scatter(ScatterSeries(0, "1,3 2,1 3,2")), axes));
        await Assert.That(string.Join(' ', drawing.Shapes.Select(_ => _.Shape.LineColorHex).Distinct())).IsEqualTo("00CA00 CA0000 FF0000");
    }
}
