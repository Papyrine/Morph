/// <summary>
/// A doughnut's rings, one to a series and the first of them inmost. Their radii are PowerPoint 16's, read off
/// its PDF of the same charts (2026-12-24), each 400 by 300pt, so that a ring alone is 139pt from its middle
/// to its rim.
/// </summary>
public class ChartRingTests
{
    static readonly string[] rings = ["1 2 3", "3 2 1", "1 1 1", "2 1 1", "1 3 1"];

    static string Explosion(double percent) => $"<c:explosion val=\"{percent}\"/>";

    static string Labels(string position = "") =>
        $"<c:dLbls>{position}<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";

    static ChartDrawing Doughnut(string series, string hole = "50", string chart = "") =>
        ChartXml.Draw(
            ChartXml.Space(
                ChartXml.Pie(series, "doughnutChart", hole == "" ? "" : $"<c:holeSize val=\"{hole}\"/>"),
                "",
                chart,
                automaticLayout: true),
            400,
            300);

    static string Series(int count, Func<int, string>? extra = null) =>
        string.Concat(Enumerable
            .Range(0, count)
            .Select(_ => ChartXml.Series(_, rings[_], extra?.Invoke(_) ?? "", "")));

    // From a slice's own middle to its inner arc and its outer
    static (double Inner, double Outer) Radii(PlacedShape slice)
    {
        var (x, y) = Middle(slice);
        var away = ChartDrawing.Outline(slice).Select(_ => Math.Sqrt(Math.Pow(_.X - x, 2) + Math.Pow(_.Y - y, 2))).ToList();
        return (away.Min(), away.Max());
    }

    static (float X, float Y) Middle(PlacedShape slice) =>
        (slice.X + slice.Width / 2, slice.Y + slice.Height / 2);

    static async Task AreRings(ChartDrawing drawing, string expected)
    {
        var office = expected.Split(' ').Select(_ => _.Split('-').Select(double.Parse).ToList()).ToList();
        await Assert.That(drawing.Shapes.Count).IsEqualTo(office.Count * 3);
        foreach (var (slice, ring) in drawing.Shapes.Zip(office.SelectMany(_ => Enumerable.Repeat(_, 3))))
        {
            var (inner, outer) = Radii(slice);
            await Assert.That(inner).IsEqualTo(ring[0]).Within(0.05);
            await Assert.That(outer).IsEqualTo(ring[1]).Within(0.05);
        }
    }

    [Test]
    [Arguments(1, "10", "13.9-139")]
    [Arguments(1, "50", "69.5-139")]
    [Arguments(2, "10", "13.9-76.45 76.45-139")]
    [Arguments(2, "50", "69.5-104.25 104.25-139")]
    [Arguments(3, "50", "69.5-92.66 92.66-115.83 115.83-139")]
    [Arguments(5, "90", "125.1-127.88 127.88-130.66 130.66-133.44 133.44-136.22 136.22-139")]
    // One that says nothing of its hole has none
    [Arguments(2, "", "0-69.5 69.5-139")]
    public Task TheRings_ShareWhatTheHoleLeaves(int count, string hole, string expected) =>
        AreRings(Doughnut(Series(count), hole), expected);

    // Each ring's slices take its own series' shares, from the same angle
    [Test]
    public async Task ARing_IsItsSeries()
    {
        var slices = Doughnut(Series(2)).Shapes;

        // The first slice of "1 2 3" is a sixth, and that of "3 2 1" a half
        await Assert.That(ChartDrawing.Outline(slices[0]).Max(_ => _.X)).IsEqualTo(200 + 104.25f * 0.866f).Within(0.1f);
        await Assert.That(ChartDrawing.Outline(slices[3]).Max(_ => _.Y)).IsEqualTo(150 + 139f).Within(0.1f);
    }

    // The outermost ring's slices are pulled out by its explosion and the rings all shrink; an inner one's is
    // not heeded
    [Test]
    [Arguments(0, 25, "0,0", "69.5-104.25 104.25-139")]
    [Arguments(1, 25, "0,27.8", "55.6-83.4 83.4-111.2")]
    [Arguments(1, 100, "0,69.5", "34.75-52.12 52.12-69.5")]
    public async Task OnlyTheOutermostRing_IsPulledApart(int exploded, double percent, string moves, string expected)
    {
        var drawing = Doughnut(Series(2, _ => _ == exploded ? Explosion(percent) : ""));

        await AreRings(drawing, expected);
        foreach (var (slice, move) in drawing.Shapes.Zip(moves.Split(',').Select(double.Parse).SelectMany(_ => Enumerable.Repeat(_, 3))))
        {
            var (x, y) = Middle(slice);
            await Assert.That(Math.Sqrt(Math.Pow(x - 200, 2) + Math.Pow(y - 150, 2))).IsEqualTo(move).Within(0.05);
        }
    }

    [Test]
    [Arguments(0, 0)]
    [Arguments(1, 20.85)]
    public async Task APointsExplosion_IsTheOutermostRings(int ring, double move)
    {
        // The slice at the foot has 11pt before the chart's edge, which 15% of the radius keeps it inside
        var slices = Doughnut(Series(2, _ => _ == ring ? $"<c:dPt><c:idx val=\"1\"/>{Explosion(50)}</c:dPt>" : "")).Shapes;
        var (x, y) = Middle(slices[ring * 3 + 1]);

        await Assert.That(Math.Sqrt(Math.Pow(x - 200, 2) + Math.Pow(y - 150, 2))).IsEqualTo(move).Within(0.1);
    }

    [Test]
    public async Task ARingWithoutAValue_KeepsItsPlace()
    {
        var series = ChartXml.Series(0, "1 2 3", properties: "") + ChartXml.Series(1, "0 0 0", properties: "") + ChartXml.Series(2, "1 1 1", properties: "");

        await AreRings(Doughnut(series), "69.5-92.66 115.83-139");
    }

    // A value below nothing is a slice of its size
    [Test]
    public async Task ANegativeValue_IsDrawnAsItsSize()
    {
        var plain = Doughnut(ChartXml.Series(0, "1 2 3")).Shapes;
        var negative = Doughnut(ChartXml.Series(0, "1 -2 3")).Shapes;

        await Assert.That(negative.Select(_ => ChartDrawing.Outline(_)[0])).IsEquivalentTo(plain.Select(_ => ChartDrawing.Outline(_)[0]));
    }

    // Any label at all stands a doughnut a sixteenth of the chart further in, and on a pie one that could go
    // outside it
    [Test]
    [Arguments("doughnutChart", "", 120.25)]
    [Arguments("pieChart", "", 120.25)]
    [Arguments("pieChart", "bestFit", 120.25)]
    [Arguments("pieChart", "outEnd", 120.25)]
    [Arguments("pieChart", "ctr", 139)]
    [Arguments("pieChart", "inEnd", 139)]
    public async Task Labels_AreLeftRoom(string kind, string position, double radius)
    {
        var place = position == "" ? "" : $"<c:dLblPos val=\"{position}\"/>";
        var drawing = ChartXml.Draw(
            ChartXml.Space(ChartXml.Pie(ChartXml.Series(0, "1 2 3", Labels(place)), kind), "", automaticLayout: true),
            400,
            300);

        await Assert.That(Radii(drawing.Shapes[0]).Outer).IsEqualTo(radius).Within(0.05);
    }

    // Halfway across its own ring
    [Test]
    public async Task ALabel_StandsInTheMiddleOfItsRing()
    {
        var drawing = Doughnut(Series(2, _ => Labels()));
        var half = drawing.Labels.Where(_ => _.Text == "3").ToList();

        // The inner ring's 3 is the half on the left, and the outer's the half on the right
        await Assert.That(half[0].CentreX).IsEqualTo(200 - 75.15f).Within(0.1f);
        await Assert.That(half[1].CentreX).IsEqualTo(200 + 105.22f).Within(0.1f);
        await Assert.That(half[0].CentreY).IsEqualTo(150).Within(0.1f);
    }

    // A doughnut whose colours vary keys its categories, in the first ring's colours, and one whose colours do
    // not its rings
    [Test]
    [Arguments("1", "A,B,C", "111111,222222,333333")]
    [Arguments("0", "S0,S1", "111111,444444")]
    public async Task ItsLegend(string vary, string names, string colors)
    {
        static string Points(params string[] fills) =>
            string.Concat(fills.Select((_, index) => $"<c:dPt><c:idx val=\"{index}\"/>{ChartXml.Properties(ChartXml.Solid(_))}</c:dPt>"));

        var categories = ChartXml.Categories(["A", "B", "C"]);
        var plot = ChartXml.Pie(
            ChartXml.Series(0, "1 2 3", Points("111111", "222222", "333333"), "", categories) +
            ChartXml.Series(1, "3 2 1", Points("444444", "555555", "666666"), "", categories),
            "doughnutChart").Replace("<c:varyColors val=\"1\"/>", $"<c:varyColors val=\"{vary}\"/>");
        var drawing = ChartXml.Draw(ChartXml.Space(plot, "", "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>", automaticLayout: true), 400, 300);
        var keys = drawing.Shapes.Where(_ => _.Shape.Subpaths == null).Select(_ => _.Shape.FillColorHex!);

        await Assert.That(string.Join(',', drawing.Texts)).IsEqualTo(names);
        await Assert.That(string.Join(',', keys)).IsEqualTo(colors);
    }
}
