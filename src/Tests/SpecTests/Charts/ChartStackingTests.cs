using static ChartXml;
using TUnit.Assertions.Enums;

/// <summary>
/// A line chart stacks as a column or an area chart does: PowerPoint 16 draws each line at the running
/// total of the series up to it, a negative value taking from it, and in a 100% stacked one at that total's
/// share of the sum of the category's sizes. The axis takes in the totals.
/// </summary>
public class ChartStackingTests
{
    const string valueLabels = "<c:dLbls><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/></c:dLbls>";

    static readonly string automatic = CategoryAxis() + ValueAxis("", labels: true);

    // The heights, in the axis's units, a line in this colour passes through, where the axis is 0 to 4
    static List<double> Levels(ChartDrawing drawing, string color)
    {
        var strokes = drawing.Strokes(color);
        return
        [
            .. strokes
                .Select(_ => _.From)
                .Append(strokes[^1].To)
                .Select(_ => Math.Round((450 - _.Y) / 100d, 3))
        ];
    }

    [Test]
    public async Task StackedLines_StandOnTheOnesBelow()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "1 2 0.5") + LineSeries(1, "1 1 2") + LineSeries(2, "2 -2 1"), "stacked")));

        await Assert.That(Levels(drawing, Colors[0])).IsEquivalentTo([1, 2, 0.5], CollectionOrdering.Matching);
        await Assert.That(Levels(drawing, Colors[1])).IsEquivalentTo([2, 3, 2.5], CollectionOrdering.Matching);
        await Assert.That(Levels(drawing, Colors[2])).IsEquivalentTo([4, 1, 3.5], CollectionOrdering.Matching);
    }

    [Test]
    public async Task PercentStackedLines_StandAtTheirShare()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "1 3") + LineSeries(1, "3 -1"), "percentStacked"), CategoryAxis() + ValueAxis("<c:max val=\"4\"/><c:min val=\"0\"/>")));

        await Assert.That(Levels(drawing, Colors[0])).IsEquivalentTo([0.25, 0.75], CollectionOrdering.Matching);
        await Assert.That(Levels(drawing, Colors[1])).IsEquivalentTo([1, 0.5], CollectionOrdering.Matching);
    }

    // Three series reaching 6 between them; the largest value of any is 3
    [Test]
    public async Task TheAxis_TakesInTheTotals()
    {
        var series = LineSeries(0, "1 2 3") + LineSeries(1, "2 1 2") + LineSeries(2, "3 2 1");
        var drawing = Draw(Space(Lines(series, "stacked"), automatic));

        await Assert.That(drawing.Texts).IsEquivalentTo(["0", "1", "2", "3", "4", "5", "6", "7"]);
    }

    [Test]
    public async Task ALabel_ReadsItsOwnValue()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "1 2") + LineSeries(1, "0.5 1.5", valueLabels), "stacked")));

        await Assert.That(drawing.Texts).IsEquivalentTo(["0.5", "1.5"]);
        await Assert.That(drawing.Label("0.5").CentreY).IsEqualTo(300f).Within(0.5f);
        await Assert.That(drawing.Label("1.5").CentreY).IsEqualTo(100f).Within(0.5f);
    }

    // Columns and lines in one chart stack apart from each other
    [Test]
    public async Task LinesOverColumns_StackOnTheirOwn()
    {
        var drawing = Draw(Space(Bars(Series(0, "2 2"), "stacked") + Lines(LineSeries(1, "1 1") + LineSeries(2, "1 2"), "stacked")));

        await Assert.That(Levels(drawing, Colors[1])).IsEquivalentTo([1d, 1], CollectionOrdering.Matching);
        await Assert.That(Levels(drawing, Colors[2])).IsEquivalentTo([2d, 3], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ThreeDLines_StackToo()
    {
        const string view = "<c:view3D><c:rotX val=\"0\"/><c:rotY val=\"0\"/><c:rAngAx val=\"1\"/></c:view3D>";
        static string Ribbons(string grouping) =>
            Lines(Series(0, "1 1") + Series(1, "1 2"), grouping).Replace("lineChart", "line3DChart");

        // With the ribbons turned a little the points still stand at their heights at the front
        var stacked = Draw(Space(Ribbons("stacked"), view: view.Replace("rotX val=\"0\"", "rotX val=\"1\"")));
        var bottom = stacked.Faces(Colors[0]);
        var top = stacked.Faces(Colors[1]);

        await Assert.That(450 - bottom.Max(_ => _.Y + _.Height)).IsEqualTo(100f).Within(4f);
        await Assert.That(450 - top.Max(_ => _.Y + _.Height)).IsEqualTo(200f).Within(4f);
        await Assert.That(450 - top.Min(_ => _.Y)).IsEqualTo(300f).Within(8f);
    }
}
