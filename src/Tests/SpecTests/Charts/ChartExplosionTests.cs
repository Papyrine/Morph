using static ChartXml;

/// <summary>
/// Slices pulled out of a pie (<c>c:explosion</c>), as PowerPoint 16 pulls them. The pie is 400pt across,
/// centred on 250, 250, its four slices alike, so their middles point up and right, down and right, and on.
/// </summary>
public class ChartExplosionTests
{
    const string quarters = "1 1 1 1";

    static string Explosion(string percent) => $"<c:explosion val=\"{percent}\"/>";

    static string Point(int index, string percent) =>
        $"<c:dPt><c:idx val=\"{index}\"/><c:bubble3D val=\"0\"/>{Explosion(percent)}</c:dPt>";

    static List<PlacedShape> Slices(string extra, string kind = "pieChart", string plot = "") =>
        [.. Draw(Space(Pie(Series(0, quarters, extra), kind, plot), "")).Shapes];

    // Each slice's box is its whole circle's
    static string Circles(IEnumerable<PlacedShape> slices) =>
        string.Join(' ', slices.Select(_ => $"{_.X + _.Width / 2:0},{_.Y + _.Height / 2:0}/{_.Width / 2:0}"));

    // The radius shrinks to 200 / 1.25, and each slice moves out by a quarter of that, 40pt or 28 each way
    [Test]
    [Arguments("pieChart", "")]
    [Arguments("doughnutChart", "<c:holeSize val=\"50\"/>")]
    public async Task ASeries(string kind, string plot)
    {
        var slices = Slices(Explosion("25"), kind, plot);

        await Assert.That(Circles(slices)).IsEqualTo("278,222/160 278,278/160 222,278/160 222,222/160");
    }

    // One point moves out by its share of the radius, and the pie keeps its size
    [Test]
    public async Task APoint()
    {
        var slices = Slices(Point(1, "10"));

        await Assert.That(Circles(slices)).IsEqualTo("250,250/200 264,264/200 250,250/200 250,250/200");
    }

    [Test]
    [Arguments("0", "250,250/160")]
    [Arguments("50", "307,307/160")]
    public async Task APointOverItsSeries(string percent, string circle)
    {
        var slices = Slices(Explosion("25") + Point(1, percent));

        await Assert.That(Circles(slices)).IsEqualTo($"278,222/160 {circle} 222,278/160 222,222/160");
    }

    // The slice at the lower right reaches 450 both ways, 50 short of the chart's edges
    [Test]
    [Arguments("100")]
    [Arguments("4000000000")]
    public async Task ASlice_StopsAtTheChartsEdge(string percent)
    {
        var slices = Slices(Point(1, percent));

        await Assert.That(Circles([slices[1]])).IsEqualTo("300,300/200");
    }

    [Test]
    public async Task ALabel_MovesWithItsSlice()
    {
        const string labels = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";
        var plain = Draw(Space(Pie(Series(0, quarters, labels)), "")).Labels;
        var pulled = Draw(Space(Pie(Series(0, quarters, Point(1, "10") + labels)), "")).Labels;

        await Assert.That(pulled[0].CentreX).IsEqualTo(plain[0].CentreX).Within(0.01f);
        await Assert.That(pulled[1].CentreX).IsEqualTo(plain[1].CentreX + 14.1f).Within(0.1f);
        await Assert.That(pulled[1].CentreY).IsEqualTo(plain[1].CentreY + 14.1f).Within(0.1f);
    }

    // Both plots of a pie of pie are pulled apart; the first pie's fourth slice is the second's points
    [Test]
    public async Task APieOfPie()
    {
        const string plot = "<c:gapWidth val=\"100\"/><c:secondPieSize val=\"75\"/>";
        var whole = Slices("", "ofPieChart", plot).Where(_ => _.Shape.FillColorHex != null).ToList();
        var pulled = Slices(Explosion("25"), "ofPieChart", plot).Where(_ => _.Shape.FillColorHex != null).ToList();

        await Assert.That(pulled.Count).IsEqualTo(whole.Count);
        foreach (var (before, after) in whole.Zip(pulled))
        {
            var across = after.X + after.Width / 2 - before.X - before.Width / 2;
            var down = after.Y + after.Height / 2 - before.Y - before.Height / 2;

            await Assert.That(after.Width).IsEqualTo(before.Width / 1.25f).Within(0.01f);
            await Assert.That(Math.Sqrt(across * across + down * down)).IsEqualTo(after.Width / 8).Within(0.01);
        }
    }

    // A 3-D pie shrinks for the slice pulled out furthest, whether a point's or the series', and shows the
    // sides of the cut: a slice's two straight faces where they turn to the viewer
    [Test]
    [Arguments("series")]
    [Arguments("point")]
    public async Task A3DPie(string pulled)
    {
        var extra = pulled == "series" ? Explosion("25") : Point(1, "25");
        var whole = Slices("", "pie3DChart");
        var slices = Slices(extra, "pie3DChart");
        var top = whole.Single(_ => _.Shape.FillColorHex == "4472C4");
        var after = slices.Single(_ => _.Shape.FillColorHex == "4472C4");

        await Assert.That(after.Width).IsEqualTo(top.Width / 1.25f).Within(0.01f);
        await Assert.That(slices.Count).IsGreaterThan(whole.Count);
    }

    // The slices the HTML export draws an inline Word chart with
    [Test]
    public async Task InAWordDocument()
    {
        var whole = ChartPackage.Slices(_ => _);
        var pulled = ChartPackage.Slices(_ => Regex.Replace(_, "(<c:ser>.*?<c:order val=\"0\"/>)", $"$1{Explosion("25")}", RegexOptions.Singleline));

        foreach (var (before, after) in whole.Zip(pulled))
        {
            await Assert.That(after.Width).IsEqualTo(before.Width / 1.25).Within(1);
            await Assert.That(Math.Abs(after.X + after.Width / 2 - before.X - before.Width / 2)).IsEqualTo(after.Width / 8 / Math.Sqrt(2)).Within(after.Width / 100);
        }
    }
}
