using static ChartXml;

/// <summary>
/// What a chart's points are drawn in where they differ: a look of a point's own (<c>c:dPt/c:spPr</c>) has
/// nothing of its series', a series' own fill covers them all, and only then does each take its turn in the
/// theme (<c>c:varyColors</c>). Read off PowerPoint 16's pictures of 32 charts and 24 more (2026-12-24).
/// </summary>
public class ChartPointTests
{
    const string legend = "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>";

    const string accent1 = "4472C4";

    const string accent2 = "ED7D31";

    const string outlined = "<a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"7030A0\"/></a:solidFill></a:ln>";

    static string Point(int index, string look) =>
        $"<c:dPt><c:idx val=\"{index}\"/>{Properties(look)}</c:dPt>";

    static string Vary(string plot, bool? varies) =>
        Regex.Replace(plot, "<c:varyColors val=\"[01]\"/>", varies is { } on ? $"<c:varyColors val=\"{(on ? 1 : 0)}\"/>" : "");

    static string Fills(IEnumerable<PlacedShape> shapes) =>
        string.Join(' ', shapes.Select(_ => _.Shape.FillColorHex ?? "none"));

    static string Lines(IEnumerable<PlacedShape> shapes) =>
        string.Join(' ', shapes.Select(_ => _.Shape.LineColorHex ?? "none"));

    static string Fills(string plot) =>
        Fills(Draw(Space(plot)).Shapes);

    [Test]
    [Arguments("pieChart")]
    [Arguments("doughnutChart")]
    public async Task ASeriesFill_CoversEverySliceOfAPieThatVaries(string kind)
    {
        var fills = Fills(Pie(Series(0, "3 2 1", properties: Solid("00B050")), kind));

        await Assert.That(fills).IsEqualTo("00B050 00B050 00B050");
    }

    [Test]
    public async Task ASeriesFill_CoversEveryColumnThatVaries()
    {
        var plot = Bars(Series(0, "3 2 1", properties: Solid("00B050")));

        await Assert.That(Fills(Vary(plot, true))).IsEqualTo("00B050 00B050 00B050");
    }

    // The schema leaves it on, and PowerPoint takes it so
    [Test]
    public async Task ColoursVary_UnlessTheChartSaysNot()
    {
        var plot = Bars(Series(0, "3 2 1", properties: ""));

        await Assert.That(Fills(Vary(plot, null))).IsEqualTo($"{accent1} {accent2} A5A5A5");
        await Assert.That(Fills(Vary(plot, true))).IsEqualTo($"{accent1} {accent2} A5A5A5");
        await Assert.That(Fills(Vary(plot, false))).IsEqualTo($"{accent1} {accent1} {accent1}");
    }

    [Test]
    public async Task ColoursDoNotVary_OverSeveralSeries()
    {
        var plot = Bars(Series(0, "3 2", properties: "") + Series(1, "1 2", properties: ""));

        await Assert.That(Fills(Vary(plot, null))).IsEqualTo($"{accent1} {accent2} {accent1} {accent2}");
    }

    [Test]
    public async Task ColoursDoNotVary_UnderAnotherPlot()
    {
        var plots = Bars(Series(0, "3 2 1", properties: "")) + ChartXml.Lines(LineSeries(1, "1 2 3", "<c:marker><c:symbol val=\"none\"/></c:marker>"));
        var fills = Draw(Space(Vary(plots, null))).Shapes.Where(_ => _.Shape.FillColorHex != null);

        await Assert.That(Fills(fills)).IsEqualTo($"{accent1} {accent1} {accent1}");
    }

    // A pie's points each have their turn
    [Test]
    [Arguments("bar", accent1)]
    [Arguments("pie", accent2)]
    public async Task APointGivenOnlyAnOutline_HasNothingOfItsSeriesFill(string kind, string expected)
    {
        var series = Series(0, "3 2 1", Point(1, outlined), Solid("00B050"));
        var shapes = Draw(Space(kind == "bar" ? Bars(series) : Pie(series))).Shapes;

        await Assert.That(Fills(shapes)).IsEqualTo($"00B050 {expected} 00B050");
        await Assert.That(Lines(shapes)).IsEqualTo("none 7030A0 none");
    }

    [Test]
    [Arguments("bar")]
    [Arguments("pie")]
    public async Task APointGivenOnlyAFill_HasNothingOfItsSeriesOutline(string kind)
    {
        var series = Series(0, "3 2 1", Point(1, Solid("FF0000")), Solid("00B050") + outlined);
        var shapes = Draw(Space(kind == "bar" ? Bars(series) : Pie(series))).Shapes;

        await Assert.That(Fills(shapes)).IsEqualTo("00B050 FF0000 00B050");
        await Assert.That(Lines(shapes)).IsEqualTo("7030A0 none 7030A0");
    }

    [Test]
    public async Task ABubbleTakesItsOwnOutline()
    {
        var plot = $"<c:bubbleChart><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/>{Point(0, Solid("FF0000") + outlined)}<c:xVal><c:numLit>{Cache("1 2")}</c:numLit></c:xVal><c:yVal><c:numLit>{Cache("1 2")}</c:numLit></c:yVal><c:bubbleSize><c:numLit>{Cache("2 1")}</c:numLit></c:bubbleSize></c:ser><c:axId val=\"1\"/><c:axId val=\"2\"/></c:bubbleChart>";
        var shapes = Draw(Space(plot, ValueAxis(extra: "<c:axPos val=\"b\"/>", id: "1") + ValueAxis())).Shapes;

        await Assert.That(Lines(shapes)).IsEqualTo("7030A0 none");
        await Assert.That(Fills(shapes)).IsEqualTo($"FF0000 {accent1}");
    }

    // An area is one shape, whatever its points are given and whether its colours vary
    [Test]
    public async Task AnAreaTakesItsSeriesFill()
    {
        var plot = Areas(Series(0, "3 2 1", Point(0, Solid("FF0000")), ""));

        await Assert.That(Fills(Vary(plot, true))).IsEqualTo($"{accent1}");
    }

    static async Task Keys(string plots, params string[] expected)
    {
        var drawing = Draw(Space(plots, chart: legend));

        await Assert.That(drawing.Texts).IsEquivalentTo(expected);
    }

    static readonly string categories = Categories(["One", "Two", "Three"]);

    // Even the same colour, and even past the last point, but not a point with no look at all
    [Test]
    [Arguments(1, true)]
    [Arguments(7, true)]
    [Arguments(1, false)]
    public async Task AChartWithAPointOfItsOwnLook_KeysItsCategories(int point, bool look)
    {
        var own = look ? Point(point, Solid(Colors[0])) : $"<c:dPt><c:idx val=\"{point}\"/><c:invertIfNegative val=\"0\"/></c:dPt>";
        var plot = Bars(Series(0, "3 2 1", own, categories: categories));

        await Keys(plot, look ? ["One", "Two", "Three"] : ["S0"]);
    }

    [Test]
    public async Task AKeyTakesItsPointsLook()
    {
        var plot = Bars(Series(0, "3 2 1", Point(1, Solid("FF00FF") + outlined), categories: categories));
        var keys = Draw(Space(plot, chart: legend)).Shapes.Skip(3).ToList();

        await Assert.That(Fills(keys)).IsEqualTo("FF0000 FF00FF FF0000");
        await Assert.That(Lines(keys)).IsEqualTo("none 7030A0 none");
    }

    [Test]
    public async Task PointsOfTwoSeries_AreNotKeyed() =>
        await Keys(Bars(Series(0, "3 2 1", Point(1, NoFill), categories: categories) + Series(1, "1 1 1")), "S0", "S1");

    [Test]
    public async Task AnAreaIsKeyedByItsSeries() =>
        await Keys(Vary(Areas(Series(0, "3 2 1", Point(1, NoFill), categories: categories)), true), "S0");

    [Test]
    public async Task APieKeysItsCategories_ThoughItsColoursDoNotVary() =>
        await Keys(Vary(Pie(Series(0, "3 2 1", categories: categories)), false), "One", "Two", "Three");

    [Test]
    public async Task PointsOfNoCategory_AreKeyedByNumber() =>
        await Keys(Bars(Series(0, "3 2 1", Point(1, NoFill))), "1", "2", "3");
}
