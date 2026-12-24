using static ChartXml;

/// <summary>
/// Where an axis that does not say starts and ends, and how far its ticks are apart, as PowerPoint 16 has them:
/// every expected label here is read off the PDF it exported (2026-12-24).
/// </summary>
public class ChartAxisRangeTests
{
    static string Text(int size) =>
        $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size * 100}\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:pPr></a:p></c:txPr>";

    static string Axes(string scaling = "", int size = 12, string position = "l", string extra = "") =>
        CategoryAxis(position: position == "l" ? "b" : "l") + ValueAxis(scaling, Text(size) + extra, labels: true, position: position);

    static string Ticks(ChartDrawing drawing) => string.Join(' ', drawing.Texts);

    // The least and the greatest, and what lies between
    static string Points(string least, string greatest) => $"{least} {greatest} {least}";

    // An axis starts at 0 unless its values keep within a sixth of the greatest. Then it starts below the least
    // by half of what they spread over.
    [Test]
    [Arguments("50", "100", "0 20 40 60 80 100 120")]
    [Arguments("83.3", "100", "0 20 40 60 80 100 120")]
    [Arguments("84", "100", "75 80 85 90 95 100 105")]
    [Arguments("90", "100", "84 86 88 90 92 94 96 98 100 102")]
    [Arguments("1000", "1190", "900 950 1000 1050 1100 1150 1200 1250")]
    [Arguments("17", "20", "15.5 16 16.5 17 17.5 18 18.5 19 19.5 20 20.5")]
    [Arguments("-100", "-95", "-101 -100 -99 -98 -97 -96 -95 -94 -93 -92")]
    [Arguments("-100", "-50", "-120 -100 -80 -60 -40 -20 0")]
    [Arguments("100", "100", "0 20 40 60 80 100 120")]
    [Arguments("0", "0", "0 0.1 0.2 0.3 0.4 0.5 0.6 0.7 0.8 0.9 1")]
    [Arguments("-1", "89.5", "-10 0 10 20 30 40 50 60 70 80 90 100")]
    [Arguments("-1", "90", "-20 0 20 40 60 80 100")]
    public async Task AnAutomaticAxis(string least, string greatest, string ticks)
    {
        foreach (var plot in new[]
                 {
                     Bars(Series(0, Points(least, greatest))),
                     Lines(LineSeries(0, Points(least, greatest))),
                     Areas(Series(0, Points(least, greatest)))
                 })
        {
            await Assert.That(Ticks(Draw(Space(plot, Axes(), automaticLayout: true), 400, 300))).IsEqualTo(ticks);
        }
    }

    // What the axis measures is where the series reach: a stacked one's totals, a share of 100%, a blank shown as 0
    [Test]
    public async Task WhatAnAxisTakesIn()
    {
        string Axis(string plot, string chart = "") =>
            Ticks(Draw(Space(plot, Axes(), chart, automaticLayout: true), 400, 300));

        var stacked = Bars(Series(0, "90 92 94") + Series(1, "6 5 6"), "stacked");
        var shares = Bars(Series(0, "95 94.7 96") + Series(1, "5 5.3 4"), "percentStacked");
        var blank = Bars(Series(0, "90 - 100"));

        await Assert.That(Axis(stacked)).IsEqualTo("84 86 88 90 92 94 96 98 100 102");
        await Assert.That(Axis(shares)).IsEqualTo("92% 93% 94% 95% 96% 97% 98% 99% 100%");
        await Assert.That(Axis(blank, "<c:dispBlanksAs val=\"gap\"/>")).IsEqualTo("84 86 88 90 92 94 96 98 100 102");
        await Assert.That(Axis(blank, "<c:dispBlanksAs val=\"zero\"/>")).IsEqualTo("0 20 40 60 80 100 120");
    }

    // An end the axis fixes is where its ticks count from
    [Test]
    [Arguments("<c:min val=\"89\"/>", "89 91 93 95 97 99 101")]
    [Arguments("<c:min val=\"0\"/>", "0 20 40 60 80 100 120")]
    [Arguments("<c:max val=\"200\"/>", "0 20 40 60 80 100 120 140 160 180 200")]
    [Arguments("<c:max val=\"100\"/><c:min val=\"0\"/>", "0 10 20 30 40 50 60 70 80 90 100")]
    public async Task AFixedEnd(string scaling, string ticks) =>
        await Assert.That(Ticks(Draw(Space(Bars(Series(0, "90 100 95")), Axes(scaling), automaticLayout: true), 400, 300))).IsEqualTo(ticks);

    // Two steps fewer than the lines of its labels that fit in the chart less 11pt at each end: at 12pt, ten on
    // 197.8pt, where five are left just under it
    [Test]
    [Arguments(12, 198.2f, 11)]
    [Arguments(12, 197.4f, 6)]
    [Arguments(24, 300f, 6)]
    [Arguments(48, 300f, 3)]
    public async Task AsManyStepsAsFitUpTheChart(int size, float height, int ticks) =>
        await Assert.That(Draw(Space(Bars(Series(0, "40 95 20")), Axes(size: size), automaticLayout: true), 400, height).Texts.Count()).IsEqualTo(ticks);

    // Bars across have a step for every seven and a half noughts, 45.6pt at 12pt
    [Test]
    [Arguments(480f, 11)]
    [Arguments(476f, 6)]
    [Arguments(160f, 3)]
    public async Task AsManyStepsAsFitAcrossIt(float width, int ticks) =>
        await Assert.That(Draw(Space(Bars(Series(0, "40 95 20"), direction: "bar"), Axes(position: "b"), automaticLayout: true), width, 300).Texts.Count()).IsEqualTo(ticks);

    // Nor closer than nine eighths of its longest number, whatever its format makes of it
    [Test]
    [Arguments("2345678", "General", 280f, 4)]
    [Arguments("2345678", "General", 320f, 6)]
    [Arguments("2345678", "0,,", 280f, 4)]
    [Arguments("23456789", "General", 320f, 4)]
    [Arguments("23456789", "General", 360f, 6)]
    [Arguments("234567890", "General", 360f, 4)]
    [Arguments("234567890", "General", 400f, 6)]
    public async Task LongNumbers_TakeFewerSteps(string value, string format, float width, int ticks) =>
        await Assert
            .That(Draw(Space(Bars(Series(0, value), direction: "bar"), Axes(position: "b", extra: $"<c:numFmt formatCode=\"{format}\" sourceLinked=\"0\"/>"), automaticLayout: true), width, 300).Texts.Count())
            .IsEqualTo(ticks);

    // Up the chart the room is the chart's own, whatever box the plot has; across it, it is the box's, here 0.8
    // of the chart's width
    [Test]
    public async Task APlotOfItsOwnBox()
    {
        string Across(float width) =>
            Ticks(Draw(Space(Bars(Series(0, "40 95 20"), direction: "bar"), Axes(position: "b")), width, 300));

        await Assert.That(Ticks(Draw(Space(Bars(Series(0, "40 95 20")), Axes()), 400, 200))).IsEqualTo("0 10 20 30 40 50 60 70 80 90 100");
        await Assert.That(Across(600)).IsEqualTo("0 10 20 30 40 50 60 70 80 90 100");
        await Assert.That(Across(560)).IsEqualTo("0 20 40 60 80 100");
        await Assert.That(Across(240)).IsEqualTo("0 50 100");
    }

    // A scatter's axis that starts away from 0 leaves its room round the points
    [Test]
    [Arguments("84", "100", "82 84 86 88 90 92 94 96 98 100 102")]
    [Arguments("90", "100", "88 90 92 94 96 98 100 102")]
    [Arguments("99", "100", "98.8 99 99.2 99.4 99.6 99.8 100 100.2")]
    [Arguments("-90", "100", "-100 -50 0 50 100 150")]
    [Arguments("50", "100", "0 20 40 60 80 100 120")]
    [Arguments("0.1", "30", "0 5 10 15 20 25 30 35")]
    [Arguments("45", "45", "0 5 10 15 20 25 30 35 40 45 50")]
    public async Task AScatter(string least, string greatest, string ticks)
    {
        var axes = ValueAxis("", Text(12), id: "1", position: "b") + ValueAxis("", Text(12), labels: true);
        var chart = Space(Scatter(ScatterSeries(0, $"1,{least} 2,{greatest}")), axes, automaticLayout: true);

        await Assert.That(Ticks(Draw(chart, 640, 480))).IsEqualTo(ticks);
    }

    static string Bubbles(string xs, string ys, int scale, string layout = "") =>
        $"""
         <c:bubbleChart><c:varyColors val="0"/>
           <c:ser><c:idx val="0"/><c:order val="0"/>{Properties(Solid(Colors[0]))}
             <c:xVal><c:numRef><c:numCache>{Cache(xs)}</c:numCache></c:numRef></c:xVal>
             <c:yVal><c:numRef><c:numCache>{Cache(ys)}</c:numCache></c:numRef></c:yVal>
             <c:bubbleSize><c:numRef><c:numCache>{Cache("1 4 1")}</c:numCache></c:numRef></c:bubbleSize>
           </c:ser>
           <c:bubbleScale val="{scale}"/><c:axId val="1"/><c:axId val="2"/>
         </c:bubbleChart>{layout}
         """;

    // Round bubbles an axis leaves 0.15 of what it would run over without them, times the bubbles' scale
    [Test]
    [Arguments("1 9 5", 50, "0 1 2 3 4 5 6 7 8 9 10")]
    [Arguments("1 9 5", 100, "-2 0 2 4 6 8 10 12")]
    [Arguments("1 2 3", 100, "0 0.5 1 1.5 2 2.5 3 3.5")]
    [Arguments("1 2 3", 200, "0 0.5 1 1.5 2 2.5 3 3.5 4")]
    [Arguments("2 2 2", 200, "0 0.5 1 1.5 2 2.5 3")]
    [Arguments("-5 12 8", 200, "-15 -10 -5 0 5 10 15 20")]
    [Arguments("95 100 98", 200, "93 94 95 96 97 98 99 100 101 102")]
    public async Task ABubbleChart(string values, int scale, string ticks)
    {
        var axes = ValueAxis("", Text(12), id: "1", position: "b") + ValueAxis("", Text(12), labels: true);
        var chart = Space(Bubbles("1 2 3", values, scale), axes, automaticLayout: true);

        await Assert.That(Ticks(Draw(chart, 640, 480))).IsEqualTo(ticks);
    }

    // The largest bubble is 0.3 of what it leaves of the chart's shorter side less 5pt at each end, whatever
    // box its plot has
    [Test]
    [Arguments(640, 480, 100, 108.46f)]
    [Arguments(300, 300, 100, 66.92f)]
    [Arguments(400, 100, 100, 20.77f)]
    [Arguments(640, 480, 50, 61.3f)]
    [Arguments(640, 480, 300, 222.63f)]
    public async Task TheLargestBubble(int width, int height, int scale, float diameter)
    {
        foreach (var automatic in new[] {true, false})
        {
            var axes = ValueAxis("", Text(12), id: "1", position: "b") + ValueAxis("", Text(12), labels: true);
            var bubbles = Draw(Space(Bubbles("1 2 3", "1 2 3", scale), axes, automaticLayout: automatic), width, height).Filled(Colors[0]);

            await Assert.That(bubbles.Max(_ => _.Width)).IsEqualTo(diameter).Within(0.05f);
        }
    }

    // A radar's rim is its greatest value, with no room past it
    [Test]
    [Arguments("50", "100", "0 10 20 30 40 50 60 70 80 90 100")]
    [Arguments("84", "100", "75 80 85 90 95 100")]
    [Arguments("90", "100", "84 86 88 90 92 94 96 98 100")]
    public async Task ARadar(string least, string greatest, string ticks)
    {
        var plot = $"<c:radarChart><c:radarStyle val=\"standard\"/><c:varyColors val=\"0\"/>{LineSeries(0, $"{least} {greatest} {least} {greatest}")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>";

        await Assert.That(Ticks(Draw(Space(plot, Axes(), automaticLayout: true), 640, 480))).IsEqualTo(ticks);
    }

    // Nor has a 3-D chart's axis, which takes a step fewer than the lines that would fill it
    [Test]
    [Arguments("1 5 2", 300, "0 0.5 1 1.5 2 2.5 3 3.5 4 4.5 5")]
    [Arguments("1 5 2", 200, "0 1 2 3 4 5")]
    [Arguments("84 100 92", 300, "75 80 85 90 95 100")]
    public async Task AColumnInDepth(string points, int height, string ticks)
    {
        var plot = Bars(Series(0, points)).Replace("barChart", "bar3DChart");
        var chart = Space(plot, Axes(), view: "<c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:rAngAx val=\"1\"/></c:view3D>", automaticLayout: true);

        await Assert.That(Ticks(Draw(chart, 400, height))).IsEqualTo(ticks);
    }
}
