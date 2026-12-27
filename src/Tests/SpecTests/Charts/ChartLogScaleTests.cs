using static ChartXml;

/// <summary>
/// A logarithmic value axis (<c>c:logBase</c>), as PowerPoint 16 scales one: whole powers of the base from 1,
/// or from below the least value, to the first at or over the greatest, with bars standing on 1.
/// </summary>
public class ChartLogScaleTests
{
    static string Log(string scaling = "", string logBase = "10", string extra = "", bool labels = false, string id = "2", string position = "l") =>
        ValueAxis($"<c:logBase val=\"{logBase}\"/>{scaling}", extra, labels, id, position);

    const string twelve = "<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"1200\"/></a:pPr></a:p></c:txPr>";

    static string Maximum(string value) => $"<c:max val=\"{value}\"/>";

    static string Minimum(string value) => $"<c:min val=\"{value}\"/>";

    // 1 to 1000 over a plot from y 450 up to 50: a decade is 133.3pt
    [Test]
    public async Task Columns()
    {
        var bars = Draw(Space(Bars(Series(0, "10 100 1000")), CategoryAxis() + Log())).Filled(Colors[0]);

        await Assert.That(Tops(bars)).IsEqualTo("317 183 50");
        await Assert.That(bars.All(_ => Math.Abs(_.Y + _.Height - 450) < 0.01)).IsTrue();
    }

    [Test]
    [Arguments("5 50 500", "10", "", "", "1 10 100 1000")]
    [Arguments("0.02 3 40", "10", "", "", "0.01 0.1 1 10 100")]
    [Arguments("2000 30000 99000", "10", "", "", "1 10 100 1000 10000 100000")]
    [Arguments("1 10 100", "10", "", "", "1 10 100")]
    [Arguments("0.5 0.9 0.7", "10", "", "", "0.1 1")]
    [Arguments("3 9 40", "2", "", "", "1 2 4 8 16 32 64")]
    [Arguments("3 900 40000", "100", "", "", "1 100 10000 1000000")]
    [Arguments("30 200 9000", "10", "5", "", "5 50 500 5000")]
    [Arguments("30 200 9000", "10", "10", "500", "10 100")]
    [Arguments("-30 -200", "10", "", "", "1 10")]
    [Arguments("0 0", "10", "", "", "1 10")]
    [Arguments("1 1", "10", "", "", "1 10")]
    [Arguments("5 50", "10", "0", "-7", "1 10 100")]
    [Arguments("5 50", "10", "50", "5", "50 500")]
    public async Task Ticks(string points, string logBase, string minimum, string maximum, string ticks)
    {
        var scaling = (maximum == "" ? "" : Maximum(maximum)) + (minimum == "" ? "" : Minimum(minimum));
        var drawing = Draw(Space(Bars(Series(0, points)), CategoryAxis() + Log(scaling, logBase, labels: true)));

        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo(ticks);
    }

    // The major unit is the factor from one tick to the next
    [Test]
    public async Task AMajorUnit()
    {
        var drawing = Draw(Space(Bars(Series(0, "30 200 90000")), CategoryAxis() + Log(extra: "<c:majorUnit val=\"100\"/>", labels: true)));

        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo("1 100 10000");
        await Assert.That(Tops(drawing.Filled(Colors[0]))).StartsWith("332");
    }

    // Twelve decades are two steps more than a chart 163pt tall takes with 9pt labels
    [Test]
    public async Task DecadesTooCloseToLabel_AreSkipped()
    {
        // As PowerPoint writes them, no number longer than nine characters
        var drawing = Draw(Space(Bars(Series(0, "0.001 20 1000000000")), CategoryAxis() + Log(labels: true)), 500, 163);

        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo("0.001 0.1 10 1000 100000 10000000 1E+09");
    }

    [Test]
    public async Task SmallPowers()
    {
        var drawing = Draw(Space(Bars(Series(0, "0.000000001 100")), CategoryAxis() + Log(labels: true)), 500, 400);

        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo("1E-09 1E-08 0.0000001 0.000001 0.00001 0.0001 0.001 0.01 0.1 1 10 100");
    }

    // More of them than the ten steps a linear axis stops at. The three categories, numbered for want of names, come last.
    [Test]
    [Arguments(220, "0.001 0.1 10 1000 100000 10000000 1E+09")]
    [Arguments(240, "0.001 0.01 0.1 1 10 100 1000 10000 100000 1000000 10000000 100000000 1E+09")]
    public async Task ManyPowers(int high, string ticks)
    {
        var drawing = Draw(
            Space(Bars(Series(0, "0.001 20 1000000000")), CategoryAxis(labels: true) + Log(labels: true, extra: twelve), automaticLayout: true),
            400,
            high);

        await Assert.That(string.Join(' ', drawing.Texts.SkipLast(3))).IsEqualTo(ticks);
    }

    // Across a chart they are not counted as numbers of their length are on a linear axis
    [Test]
    [Arguments(370, "1 100 10000 1000000 100000000")]
    [Arguments(400, "1 10 100 1000 10000 100000 1000000 10000000 100000000")]
    public async Task PowersAcross(int wide, string ticks)
    {
        var drawing = Draw(
            Space(ChartXml.Bars(Series(0, "1 20 100000000"), direction: "bar"), CategoryAxis(labels: true) + Log(labels: true, extra: twelve), automaticLayout: true),
            wide,
            300);

        await Assert.That(string.Join(' ', drawing.Texts.SkipLast(3))).IsEqualTo(ticks);
    }

    // 0.1 to 10, so 1 is half way up: a value under it hangs down from it, and the category axis is there
    [Test]
    public async Task ColumnsStandOnOne()
    {
        var line = $"<c:spPr><a:ln w=\"12700\">{Solid("FF00FF")}</a:ln></c:spPr>";
        var drawing = Draw(Space(Bars(Series(0, "0.1 10")), CategoryAxis(extra: line) + Log()));

        await Assert.That(string.Join(' ', drawing.Filled(Colors[0]).Select(_ => $"{_.Y:0}+{_.Height:0}"))).IsEqualTo("250+200 50+200");
        await Assert.That(drawing.Strokes("FF00FF").Single().From.Y).IsEqualTo(250).Within(0.1f);
    }

    [Test]
    [Arguments("zero")]
    [Arguments("gap")]
    public async Task WhatHasNoLogarithm_IsNotDrawn(string blanks)
    {
        var setting = $"<c:dispBlanksAs val=\"{blanks}\"/>";
        var columns = Draw(Space(Bars(Series(0, "10 0 -5 100")), CategoryAxis() + Log(), setting));
        var line = Draw(Space(Lines(LineSeries(0, "10 0 100 10", Marker("circle", 8, Colors[0]))), CategoryAxis() + Log(), setting));

        await Assert.That(columns.Shapes.Count).IsEqualTo(2);
        await Assert.That(line.Strokes(Colors[0]).Count).IsEqualTo(1);
        await Assert.That(line.Filled(Colors[0]).Count).IsEqualTo(3);
    }

    // 10 and then 990 over it, on 1 to 1000
    [Test]
    public async Task StackedColumns()
    {
        var drawing = Draw(Space(Bars(Series(0, "10") + Series(1, "990"), "stacked"), CategoryAxis() + Log()));

        await Assert.That(Tops(drawing.Filled(Colors[0]))).IsEqualTo("317");
        await Assert.That(Tops(drawing.Filled(Colors[1]))).IsEqualTo("50");
        await Assert.That(drawing.Filled(Colors[1]).Single().Height).IsEqualTo(266.7f).Within(0.1f);
    }

    [Test]
    public async Task BarsAcross()
    {
        var bars = Draw(Space(Bars(Series(0, "10 100"), direction: "bar"), CategoryAxis(position: "l") + Log(position: "b"))).Filled(Colors[0]);

        await Assert.That(string.Join(' ', bars.Select(_ => $"{_.X:0}+{_.Width:0}"))).IsEqualTo("50+200 50+400");
    }

    [Test]
    public async Task Reversed()
    {
        var bars = Draw(Space(Bars(Series(0, "10 100")), CategoryAxis() + Log("<c:orientation val=\"maxMin\"/>"))).Filled(Colors[0]);

        await Assert.That(string.Join(' ', bars.Select(_ => $"{_.Y:0}+{_.Height:0}"))).IsEqualTo("50+200 50+400");
    }

    [Test]
    public async Task AnArea()
    {
        var area = Draw(Space(Areas(Series(0, "10 100 1")), CategoryAxis() + Log())).Shapes.Single();

        await Assert.That(string.Join(' ', ChartDrawing.Outline(area).Select(_ => $"{_.Y:0}"))).IsEqualTo("250 50 450 450 450 450");
    }

    [Test]
    public async Task AScatter_OnBothAxes()
    {
        var axes = Log(id: "1", position: "b") + Log();
        var drawing = Draw(Space(Scatter(ScatterSeries(0, "1,1 10,100 100,10")), axes));

        await Assert.That(string.Join(' ', drawing.Strokes(Colors[0]).Select(_ => $"{_.To.X:0},{_.To.Y:0}"))).IsEqualTo("250,50 450,250");
    }

    // Four spokes from 250, 250; the greatest value, 1000, reaches the rim
    [Test]
    public async Task ARadar()
    {
        var plot = $"<c:radarChart><c:radarStyle val=\"standard\"/><c:varyColors val=\"0\"/>{LineSeries(0, "10 100 1000 1")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>";
        var strokes = Draw(Space(plot, CategoryAxis() + Log())).Strokes(Colors[0]);
        var distances = strokes.Select(_ => Math.Sqrt(Math.Pow(_.From.X - 250, 2) + Math.Pow(_.From.Y - 250, 2))).ToList();

        await Assert.That(distances[0] / distances[2]).IsEqualTo(1 / 3.0).Within(0.01);
        await Assert.That(distances[1] / distances[2]).IsEqualTo(2 / 3.0).Within(0.01);
        await Assert.That(distances[3]).IsEqualTo(0).Within(0.1);
    }

    [Test]
    public async Task A3DColumn()
    {
        var plot = Bars(Series(0, "10 100")).Replace("barChart", "bar3DChart");


        // Each bar's top and side are drawn before its front
        var faces = Draw(Space(plot, CategoryAxis() + Log(), view: ChartDepthXml.AtRightAngles)).Faces(Colors[0]);
        PlacedShape[] fronts = [Front(faces[..3]), Front(faces[3..])];

        await Assert.That(fronts[0].Height / fronts[1].Height).IsEqualTo(0.5f).Within(0.01f);
    }

    // The one of a bar's faces that is upright on the page
    static PlacedShape Front(List<PlacedShape> faces) =>
        faces.Single(_ => ChartDrawing.Outline(_).DistinctBy(point => (Math.Round(point.X, 1), 0)).Count() == 2 &&
                          ChartDrawing.Outline(_).DistinctBy(point => (Math.Round(point.Y, 1), 0)).Count() == 2);

    // A base under 2 is a damaged file's, and the axis is an ordinary one
    [Test]
    [Arguments("0")]
    [Arguments("1")]
    [Arguments("-10")]
    [Arguments("1E9")]
    [Arguments("NaN")]
    public async Task ABaseThatIsNone(string logBase)
    {
        var bars = Draw(Space(Bars(Series(0, "1 2")), CategoryAxis() + Log(Maximum("4"), logBase))).Filled(Colors[0]);

        await Assert.That(Tops(bars)).IsEqualTo("350 250");
    }

    static string Tops(IEnumerable<PlacedShape> bars) =>
        string.Join(' ', bars.Select(_ => $"{_.Y:0}"));
}
