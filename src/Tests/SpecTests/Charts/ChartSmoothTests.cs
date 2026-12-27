using static ChartXml;

/// <summary>
/// The curve through a smoothed line's points (<c>c:smooth</c>). The points and the control points between
/// them are those of PowerPoint 16's PDF of the same chart (2026-12-24), in points on the page.
/// </summary>
public class ChartSmoothTests
{
    static List<(float X, float Y)> Curve(IReadOnlyList<(float X, float Y)> points, bool startsAtGap, bool endsAtGap) =>
        [.. SmoothedLine.Curves(points, startsAtGap, endsAtGap).SelectMany((curve, index) => curve.Skip(index == 0 ? 0 : 1))];

    [Test]
    public async Task ALine()
    {
        var curve = Curve([(87.68f, 130.84f), (163.84f, 90.2f), (240, 171.48f), (316.16f, 100.36f), (392.32f, 80.04f)], false, false);

        await Follows(curve, (87.68, 130.84), (113.07, 117.29), (138.45, 83.43), (163.84, 90.2));
        await Follows(curve, (163.84, 90.2), (189.23, 96.97), (214.61, 169.79), (240, 171.48));
        await Follows(curve, (316.16, 100.36), (341.55, 85.12), (366.93, 86.81), (392.32, 80.04));
    }

    [Test]
    public async Task UpToAGap_SetsOffHalfAsFar()
    {
        var before = Curve([(553.4f, 130.84f), (601, 90.2f), (648.6f, 171.48f)], false, true);
        var after = Curve([(743.8f, 100.36f), (791.4f, 80.04f), (839, 120.68f), (886.6f, 59.72f)], true, false);

        await Follows(before, (601, 90.2), (616.87, 96.97), (640.67, 157.93), (648.6, 171.48));
        await Follows(after, (743.8, 100.36), (751.73, 96.97), (775.53, 76.65), (791.4, 80.04));
        await Follows(after, (839, 120.68), (854.87, 117.29), (870.73, 80.04), (886.6, 59.72));
    }

    // A flat stroke before a steep one: the arms are shortened to half its length, both alike
    [Test]
    public async Task BesideAMuchLongerStroke_TheArmsAreShorter()
    {
        var curve = Curve([(561.33f, 492.28f), (624.8f, 492.28f), (688.27f, 329.72f), (751.73f, 329.72f), (815.2f, 329.72f), (878.67f, 411)], false, false);

        await Follows(curve, (561.33, 492.28), (580.86, 492.28), (605.27, 517.292), (624.8, 492.28));
        await Follows(curve, (624.8, 492.28), (645.96, 465.187), (667.11, 356.81), (688.27, 329.72));
        await Follows(curve, (688.27, 329.72), (707.8, 304.71), (732.2, 329.72), (751.73, 329.72));
    }

    [Test]
    public async Task PointsOnOneAnother()
    {
        var curve = Curve([(10, 10), (10, 10), (50, 90), (50, 90), (10, 10)], false, false);

        await Assert.That(curve.All(_ => float.IsFinite(_.X) && float.IsFinite(_.Y))).IsTrue();
        await Assert.That(curve[^1]).IsEqualTo((10f, 10f));
    }

    [Test]
    [Arguments("", true)]
    [Arguments("<c:smooth/>", true)]
    [Arguments("<c:smooth val=\"1\"/>", true)]
    [Arguments("<c:smooth val=\"0\"/>", false)]
    public async Task ASeriesThatDoesNotSay_IsSmoothed(string smooth, bool curved)
    {
        var plots = new[]
        {
            Lines(LineSeries(0, "1 3 2", smooth: smooth)),
            Lines(LineSeries(0, "1 3 2", smooth: smooth)).Replace("lineChart", "stockChart")
        };
        foreach (var plot in plots)
        {
            await Assert.That(Strokes(Draw(Space(plot))).Select(_ => _.Count > 2)).IsEquivalentTo(curved ? [true] : new[] {false, false});
        }

        var scatter = Draw(Space(Scatter(ScatterSeries(0, "1,1 2,3 3,2", smooth)), ValueAxis(id: "1", position: "b") + ValueAxis()));
        await Assert.That(Strokes(scatter).Select(_ => _.Count > 2)).IsEquivalentTo(curved ? [true] : new[] {false, false});
    }

    [Test]
    public async Task ARadar_IsNot()
    {
        var plot = Lines(LineSeries(0, "1 3 2", smooth: "")).Replace("lineChart", "radarChart").Replace("<c:grouping val=\"standard\"/>", "<c:radarStyle val=\"standard\"/>");

        await Assert.That(Strokes(Draw(Space(plot))).All(_ => _.Count == 2)).IsTrue();
    }

    [Test]
    public async Task AGap_PartsTheCurve()
    {
        const string gap = "<c:dispBlanksAs val=\"gap\"/>";
        var dots = Marker("circle", 8, Colors[0]);
        var drawing = Draw(Space(Lines(LineSeries(0, "1 3 - 2 1 3 - 1", dots, smooth: "")), chart: gap));
        var strokes = Strokes(drawing);

        // A point with a gap either side has its marker and no stroke
        await Assert.That(strokes.Select(_ => (_[0], _[^1]))).IsEquivalentTo([((75f, 350f), (125f, 150f)), ((225f, 250f), (325f, 150f))]);
        await Assert.That(drawing.Filled(Colors[0]).Count).IsEqualTo(6);
    }

    // The curve dips under the line between the two points at 0, and PowerPoint cuts it at the axis
    [Test]
    public async Task ACurveOutsideThePlot_IsCut()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "4 0 0 4", smooth: ""))));
        var curve = Strokes(drawing).Single();

        await Assert.That(curve.Max(_ => _.Y)).IsGreaterThan(455);
        await Assert.That(drawing.Clips.Count).IsEqualTo(1);
    }

    static List<List<(float X, float Y)>> Strokes(ChartDrawing drawing) =>
    [
        .. drawing.Shapes
            .Where(_ => _.Shape is {FillColorHex: null, Subpaths: not null} && _.Shape.LineColorHex == Colors[0])
            .Select(ChartDrawing.Outline)
    ];

    // The strokes keep within a tenth of a point of the curve Office drew from one point to the next
    static async Task Follows(List<(float X, float Y)> strokes, (double X, double Y) from, (double X, double Y) leaving, (double X, double Y) arriving, (double X, double Y) to)
    {
        for (var step = 0; step <= 20; step++)
        {
            var along = step / 20d;
            var left = 1 - along;

            double At(double start, double first, double second, double end) =>
                left * left * left * start + 3 * left * left * along * first + 3 * left * along * along * second + along * along * along * end;

            var office = (X: At(from.X, leaving.X, arriving.X, to.X), Y: At(from.Y, leaving.Y, arriving.Y, to.Y));
            var off = strokes.Zip(strokes.Skip(1)).Min(_ => Away(office, _.First, _.Second));
            await Assert.That(off).IsLessThan(0.1);
        }
    }

    static double Away((double X, double Y) point, (float X, float Y) from, (float X, float Y) to)
    {
        var (width, height) = ((double) to.X - from.X, (double) to.Y - from.Y);
        var length = width * width + height * height;
        var along = length > 0 ? Math.Clamp(((point.X - from.X) * width + (point.Y - from.Y) * height) / length, 0, 1) : 0;
        return Math.Sqrt(Math.Pow(point.X - from.X - along * width, 2) + Math.Pow(point.Y - from.Y - along * height, 2));
    }
}
