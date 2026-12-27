using static ChartXml;

/// <summary>
/// The order a legend lists a chart's series in, read off PowerPoint 16's pictures of the same charts
/// (2026-12-25): from the top down as they stand in the plot, where that is one over another.
/// </summary>
public class ChartLegendOrderTests
{
    static string Legend(string position) =>
        $"<c:legend><c:legendPos val=\"{position}\"/><c:overlay val=\"0\"/></c:legend>";

    static string Three => Series(0, "1 3") + Series(1, "2 1") + Series(2, "1 2");

    static string Listed(string plots, string position, string? axes = null) =>
        string.Join(' ', Draw(Space(plots, axes, Legend(position))).Texts.Where(_ => _[0] == 'S'));

    [Test]
    [Arguments("col", "clustered", "r", "S0 S1 S2")]
    [Arguments("col", "stacked", "r", "S2 S1 S0")]
    [Arguments("col", "percentStacked", "l", "S2 S1 S0")]
    [Arguments("col", "stacked", "tr", "S2 S1 S0")]
    [Arguments("col", "stacked", "b", "S0 S1 S2")]
    [Arguments("col", "stacked", "t", "S0 S1 S2")]
    [Arguments("bar", "clustered", "r", "S2 S1 S0")]
    [Arguments("bar", "clustered", "b", "S2 S1 S0")]
    [Arguments("bar", "stacked", "r", "S0 S1 S2")]
    [Arguments("bar", "percentStacked", "b", "S0 S1 S2")]
    public async Task OfBars(string direction, string grouping, string position, string listed) =>
        await Assert.That(Listed(Bars(Three, grouping, direction), position)).IsEqualTo(listed);

    // Its first series is at the top of each category
    [Test]
    [Arguments("r")]
    [Arguments("b")]
    public async Task OfBarsReadDownwards(string position)
    {
        var axes = CategoryAxis(position: "l").Replace("minMax", "maxMin") + ValueAxis(position: "b");

        await Assert.That(Listed(Bars(Three, direction: "bar"), position, axes)).IsEqualTo("S0 S1 S2");
    }

    [Test]
    [Arguments("standard", "r", "S0 S1 S2")]
    [Arguments("stacked", "r", "S2 S1 S0")]
    [Arguments("percentStacked", "r", "S2 S1 S0")]
    [Arguments("stacked", "b", "S0 S1 S2")]
    public async Task OfLinesAndAreas(string grouping, string position, string listed)
    {
        await Assert.That(Listed(Lines(Three, grouping), position)).IsEqualTo(listed);
        await Assert.That(Listed(Areas(Three, grouping), position)).IsEqualTo(listed);
    }

    // Each plot by itself, in the file's order
    [Test]
    [Arguments("r", "S1 S0 S2")]
    [Arguments("b", "S0 S1 S2")]
    public async Task OfACombination(string position, string listed) =>
        await Assert.That(Listed(Bars(Series(0, "1 3") + Series(1, "2 1"), "stacked") + Lines(LineSeries(2, "1 2")), position)).IsEqualTo(listed);

    [Test]
    [Arguments("r", "4-5 3-4 2-3 1-2 0-1")]
    [Arguments("b", "0-1 1-2 2-3 3-4 4-5")]
    public async Task OfASurfacesBands(string position, string listed)
    {
        const string depth = "<c:serAx><c:axId val=\"3\"/><c:scaling/><c:delete val=\"1\"/><c:axPos val=\"b\"/><c:crossAx val=\"1\"/></c:serAx>";
        var surface = $"<c:surfaceChart>{Series(0, "1 3 2")}{Series(1, "2 4.9 3")}<c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/></c:surfaceChart>";
        var texts = Draw(Space(surface, CategoryAxis() + ValueAxis().Replace("<c:max val=\"4\"/>", "<c:max val=\"5\"/>") + depth, Legend(position), ChartDepthXml.FromAbove)).Texts;

        await Assert.That(string.Join(' ', texts.Where(_ => _.Contains('-')))).IsEqualTo(listed);
    }
}
