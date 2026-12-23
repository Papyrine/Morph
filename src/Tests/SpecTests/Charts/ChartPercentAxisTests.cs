using static ChartXml;

/// <summary>
/// The value axis of a 100% stacked chart ends at 100%: it is the one axis PowerPoint 16 leaves no room
/// past its data on. It steps by 10% where its labels fit, by 20 or 50 where they do not, and takes in
/// shares below nothing as any axis does.
/// </summary>
public class ChartPercentAxisTests
{
    static readonly string automatic = CategoryAxis() + ValueAxis("", labels: true);

    static IEnumerable<string> Percents(ChartDrawing drawing) => drawing.Texts.Where(_ => _.EndsWith('%'));

    [Test]
    [Arguments("bar")]
    [Arguments("line")]
    [Arguments("area")]
    public async Task APercentAxis_EndsAtTheWhole(string kind)
    {
        var plot = kind switch
        {
            "bar" => Bars(Series(0, "1 2 3") + Series(1, "2 1 2"), "percentStacked"),
            "line" => Lines(LineSeries(0, "1 2 3") + LineSeries(1, "2 1 2"), "percentStacked"),
            _ => Areas(Series(0, "1 2 3") + Series(1, "2 1 2"), "percentStacked")
        };
        var drawing = Draw(Space(plot, automatic));

        await Assert.That(Percents(drawing)).IsEquivalentTo(["0%", "10%", "20%", "30%", "40%", "50%", "60%", "70%", "80%", "90%", "100%"]);
    }

    // The least share, two sevenths below nothing, with the room every axis leaves past its data
    [Test]
    public async Task APercentAxis_ReachesBelowNothing()
    {
        var drawing = Draw(Space(Bars(Series(0, "3 -2 4") + Series(1, "1 5 4"), "percentStacked"), automatic));

        await Assert.That(Percents(drawing)).IsEquivalentTo(["-40%", "-20%", "0%", "20%", "40%", "60%", "80%", "100%"]);
    }

    [Test]
    public async Task APercentAxisAllBelowNothing_EndsAtMinusTheWhole()
    {
        var drawing = Draw(Space(Bars(Series(0, "-3 -2 -4") + Series(1, "-1 -5 -4"), "percentStacked"), automatic));

        await Assert.That(Percents(drawing).Order().First()).IsEqualTo("-10%");
        await Assert.That(drawing.Texts).Contains("-100%");
        await Assert.That(drawing.Texts).Contains("0%");
        await Assert.That(drawing.Texts).DoesNotContain("-120%");
    }

    // Read off PowerPoint 16 at two sizes of chart and three of text: a percent axis steps by 10% where its
    // labels stand 1.16 of their height apart, or across the page of their width, and by 20 or 50 where not
    [Test]
    [Arguments(130f, 9, 11)]
    [Arguments(128f, 12, 6)]
    [Arguments(125f, 18, 3)]
    [Arguments(58f, 6, 6)]
    [Arguments(58f, 9, 3)]
    public async Task APercentAxis_StepsAsItsLabelsFit(float plotHeight, int size, int labels)
    {
        var axis = CategoryAxis() + ValueAxis("", $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size * 100}\"/></a:pPr></a:p></c:txPr>", labels: true);
        var chart = Space(Bars(Series(0, "1 2 3") + Series(1, "2 1 2"), "percentStacked"), axis);
        var drawing = Draw(chart, 500, plotHeight / 0.8f);

        await Assert.That(Percents(drawing).Count()).IsEqualTo(labels);
    }

    [Test]
    [Arguments(191f, 6)]
    [Arguments(430f, 11)]
    [Arguments(111f, 3)]
    public async Task APercentAxisAcross_StepsAsItsLabelsFit(float plotWidth, int labels)
    {
        var axis = CategoryAxis(position: "l") + ValueAxis("", labels: true, position: "b");
        var chart = Space(Bars(Series(0, "1 2 3") + Series(1, "2 1 2"), "percentStacked", "bar"), axis);
        var drawing = Draw(chart, plotWidth / 0.8f);

        await Assert.That(Percents(drawing).Count()).IsEqualTo(labels);
    }

    [Test]
    public async Task APercentAxis_KeepsAMaximumOfItsOwn()
    {
        var axis = CategoryAxis() + ValueAxis("<c:max val=\"1.2\"/>", labels: true);
        var drawing = Draw(Space(Bars(Series(0, "1 2 3") + Series(1, "2 1 2"), "percentStacked"), axis));

        await Assert.That(Percents(drawing)).IsEquivalentTo(["0%", "20%", "40%", "60%", "80%", "100%", "120%"]);
    }
}
