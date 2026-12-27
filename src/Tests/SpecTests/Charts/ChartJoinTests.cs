using static ChartXml;

/// <summary>
/// What joins the points of a category in a chart of lines or areas: drop lines (<c>c:dropLines</c>), high-low lines
/// (<c>c:hiLowLines</c>) and up-down bars (<c>c:upDownBars</c>). What is expected is where PowerPoint 16 drew them on the
/// same charts (2026-12-27, 40 charts). The plot is 400pt square at 50, 50, and a unit of its values is 100pt.
/// </summary>
public class ChartJoinTests
{
    const string dropColor = "111111";
    const string highLowColor = "222222";
    const string up = "333333";
    const string down = "444444";

    static readonly string drop = $"<c:dropLines>{Properties($"<a:ln w=\"12700\">{Solid(dropColor)}</a:ln>")}</c:dropLines>";

    static readonly string highLow = $"<c:hiLowLines>{Properties($"<a:ln w=\"12700\">{Solid(highLowColor)}</a:ln>")}</c:hiLowLines>";

    static string Bodies(int gap) =>
        $"<c:upDownBars><c:gapWidth val=\"{gap}\"/><c:upBars>{Properties(Solid(up))}</c:upBars><c:downBars>{Properties(Solid(down))}</c:downBars></c:upDownBars>";

    static string All => drop + highLow + Bodies(300);

    static string LinesOf(params string[] series) =>
        string.Concat(series.Select((_, index) => LineSeries(index, _)));

    static string Rules(ChartDrawing drawing, string color) =>
        string.Join(", ", drawing.Strokes(color).Select(_ => $"{_.From.X:0} {Math.Min(_.From.Y, _.To.Y):0} {Math.Max(_.From.Y, _.To.Y):0}"));

    // Each as its left, top, right and foot
    static string Boxes(ChartDrawing drawing) =>
        string.Join(", ", drawing.Shapes.Where(_ => _.Shape.FillColorHex is up or down).Select(_ => $"{(_.Shape.FillColorHex == up ? "up" : "down")} {_.X:0} {_.Y:0} {_.X + _.Width:0} {_.Y + _.Height:0}"));

    // From the highest of all the series to the lowest, and from the first to the last
    [Test]
    public async Task InAChartOfLines()
    {
        var drawing = Draw(Space(Lines(LinesOf("1 3", "4 0", "2 1") + All)));

        await Assert.That(Rules(drawing, dropColor)).IsEqualTo("150 50 450, 350 150 450");
        await Assert.That(Rules(drawing, highLowColor)).IsEqualTo("150 50 350, 350 150 450");
        await Assert.That(Boxes(drawing)).IsEqualTo("up 125 250 175 350, down 325 150 375 350");
    }

    // One series has nothing to be joined to but its axis
    [Test]
    public async Task OfOneSeries_AreItsDropLines()
    {
        var drawing = Draw(Space(Lines(LinesOf("1 3") + All)));

        await Assert.That(Rules(drawing, dropColor)).IsEqualTo("150 350 450, 350 150 450");
        await Assert.That(Rules(drawing, highLowColor)).IsEqualTo("");
        await Assert.That(Boxes(drawing)).IsEqualTo("");
    }

    // Under the lines and markers there are, drop lines first and bars last
    [Test]
    public async Task TheirOrder()
    {
        var shapes = Draw(Space(Lines(LinesOf("1 3", "4 0") + All))).Shapes;
        var kinds = shapes
            .Select(_ => (_.Shape.FillColorHex ?? _.Shape.LineColorHex) switch
            {
                dropColor => "drop",
                highLowColor => "high-low",
                up or down => "bar",
                _ => "line"
            })
            .Aggregate(new List<string>(), (all, kind) => all.Count > 0 && all[^1] == kind ? all : [.. all, kind]);

        await Assert.That(string.Join(' ', kinds)).IsEqualTo("line drop high-low bar");
    }

    // Lines that stack are joined where they are drawn
    [Test]
    public async Task OfStackedLines()
    {
        var drawing = Draw(Space(Lines(LinesOf("1 2", "2 1", "1 1") + All, "stacked")));

        await Assert.That(Rules(drawing, dropColor)).IsEqualTo("150 50 450, 350 50 450");
        await Assert.That(Rules(drawing, highLowColor)).IsEqualTo("150 50 350, 350 50 250");
        await Assert.That(Boxes(drawing)).IsEqualTo("up 125 50 175 350, up 325 50 375 250");
    }

    // A drop line goes through every point to the axis, on both sides of it
    [Test]
    [Arguments("1 -1", "2 1", "150 50 250, 350 150 350")]
    [Arguments("-1 -2", "-2 -1", "150 250 450, 350 250 450")]
    public async Task ADropLine_ReachesTheAxis(string first, string second, string expected)
    {
        var axes = CategoryAxis() + ValueAxis("<c:max val=\"2\"/><c:min val=\"-2\"/>");
        await Assert.That(Rules(Draw(Space(Lines(LinesOf(first, second) + drop), axes)), dropColor)).IsEqualTo(expected);
    }

    // An up bar is one that ends higher on the page
    [Test]
    public async Task ReversedValues_TurnTheBarsAbout()
    {
        var axes = CategoryAxis() + ValueAxis("<c:orientation val=\"maxMin\"/><c:max val=\"4\"/><c:min val=\"0\"/>");
        await Assert.That(Boxes(Draw(Space(Lines(LinesOf("1 3", "2 1") + All), axes)))).IsEqualTo("down 125 150 175 250, up 325 150 375 350");
    }

    // One that ends where it starts is a down bar
    [Test]
    public async Task OfEqualValues_IsADownBar() =>
        await Assert.That(Boxes(Draw(Space(Lines(LinesOf("2 2", "2 3") + All))))).IsEqualTo("down 125 250 175 250, up 325 150 375 250");

    // Where the ends of the chart are on ticks a bar there is moved inside the plot, not cut
    [Test]
    public async Task OnTicks_TheBarsStandInside()
    {
        var axes = CategoryAxis() + ValueAxis(extra: "<c:crossBetween val=\"midCat\"/>");
        var drawing = Draw(Space(Lines(LinesOf("1 3 1", "2 1 4") + All), axes));

        await Assert.That(Boxes(drawing)).IsEqualTo("up 50 250 100 350, down 225 150 275 350, up 400 50 450 350");
        await Assert.That(Rules(drawing, highLowColor)).IsEqualTo("50 250 350, 250 150 350, 450 50 350");
    }

    // A bar needs both its ends, and the lines go by what there is
    [Test]
    public async Task OfMissingValues()
    {
        var drawing = Draw(Space(Lines(LinesOf("- 3", "4 2", "2 -") + All), chart: "<c:dispBlanksAs val=\"gap\"/>"));

        await Assert.That(Rules(drawing, dropColor)).IsEqualTo("150 50 450, 350 150 450");
        await Assert.That(Rules(drawing, highLowColor)).IsEqualTo("150 50 250, 350 150 250");
        await Assert.That(Boxes(drawing)).IsEqualTo("");
    }

    // They stand over areas
    [Test]
    [Arguments("standard", "150 50 450, 350 150 450")]
    [Arguments("stacked", "150 50 450, 350 50 450")]
    public async Task UnderAnArea(string grouping, string expected)
    {
        var series = grouping == "stacked" ? Series(0, "1 3") + Series(1, "3 1") : Series(0, "4 3") + Series(1, "3 1");
        var drawing = Draw(Space(Areas(series + drop, grouping)));

        await Assert.That(Rules(drawing, dropColor)).IsEqualTo(expected);
        await Assert.That(drawing.Shapes[^1].Shape.LineColorHex).IsEqualTo(dropColor);
    }

    // Lines of a combination are joined as those of a chart of their own, and its bars are not
    [Test]
    public async Task OverBars()
    {
        var drawing = Draw(Space(Bars(Series(0, "4 4")) + Lines(LineSeries(1, "1 3") + LineSeries(2, "2 1") + highLow)));
        await Assert.That(Rules(drawing, highLowColor)).IsEqualTo("150 250 350, 350 150 350");
    }
}
