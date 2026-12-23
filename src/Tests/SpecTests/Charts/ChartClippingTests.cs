using static ChartXml;

/// <summary>
/// What passes an axis's fixed bounds is cut at the plot's edge, as PowerPoint 16 cuts it. The plot is 50 to
/// 450 both ways, and its value axis runs 0 to 4, so a value of 5 would stand at y -50.
/// </summary>
public class ChartClippingTests
{
    const string labels = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";

    const string dots = "<c:marker><c:symbol val=\"circle\"/><c:size val=\"8\"/></c:marker>";

    static readonly string across = CategoryAxis(position: "l") + ValueAxis(position: "b");

    static readonly string scatterAxes = ValueAxis(id: "1", position: "b") + ValueAxis();

    [Test]
    public async Task AColumnPastTheMaximum()
    {
        var drawing = Draw(Space(Bars(Series(0, "2 5 6"))));

        await Assert.That(Shown(drawing)).IsEqualTo("50,250 183,450 | 183,50 317,450 | 317,50 450,450");
    }

    [Test]
    public async Task ABarPastTheMaximum()
    {
        var drawing = Draw(Space(Bars(Series(0, "2 5"), direction: "bar"), across));

        await Assert.That(Shown(drawing)).IsEqualTo("50,250 250,450 | 50,50 450,250");
    }

    [Test]
    public async Task AColumnUnderTheMinimum_IsNotDrawn()
    {
        var drawing = Draw(Space(Bars(Series(0, "1 3")), CategoryAxis() + ValueAxis("<c:max val=\"6\"/><c:min val=\"2\"/>")));

        await Assert.That(Shown(drawing)).IsEqualTo("250,350 450,450");
    }

    [Test]
    public async Task ANegativeColumnPastTheMinimum()
    {
        var drawing = Draw(Space(Bars(Series(0, "2 -5")), CategoryAxis() + ValueAxis("<c:max val=\"2\"/><c:min val=\"-2\"/>")));

        await Assert.That(Shown(drawing)).IsEqualTo("50,50 250,250 | 250,250 450,450");
    }

    // 3 and 3 stand on one another to 6, and 5 leaves the second wholly over the plot
    [Test]
    public async Task StackedColumnsPastTheMaximum()
    {
        var drawing = Draw(Space(Bars(Series(0, "3 5") + Series(1, "3 1"), "stacked")));

        await Assert.That(Shown(drawing)).IsEqualTo("50,150 250,450 | 50,50 250,150 | 250,50 450,450");
    }

    [Test]
    public async Task ALine()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "2 6 2 1"))));

        // Cut, not bent: each stroke still aims at the value past the edge
        await Assert.That(drawing.Strokes(Colors[0])[0]).IsEqualTo(((100, 250), (200, -150)));
        await Assert.That(drawing.Shapes.All(_ => drawing.Clips.ContainsKey(_))).IsTrue();
        await Assert.That(drawing.Clips.Values.Select(_ => (_.X, _.Y, _.Width, _.Height)).Distinct().Single()).IsEqualTo((50, 50, 400, 400));
    }

    [Test]
    public async Task ALinesMarkers_AreWholeInsideAndNoneOutside()
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "0 4 5 -1", dots))));
        var markers = drawing.Filled(Colors[0]);

        await Assert.That(markers.Select(_ => (_.X + _.Width / 2, _.Y + _.Height / 2))).IsEquivalentTo([(100f, 450f), (200f, 50f)]);
        await Assert.That(markers.Any(drawing.Clips.ContainsKey)).IsFalse();
    }

    [Test]
    public async Task AnArea()
    {
        var drawing = Draw(Space(Areas(Series(0, "2 6 2"))));

        await Assert.That(Shown(drawing)).IsEqualTo("117,50 383,450");
    }

    [Test]
    public async Task AScatterIsCutBothWays()
    {
        var drawing = Draw(Space(Scatter(ScatterSeries(0, "1,1 6,1 6,9 1,9")), scatterAxes));

        // The stroke at x 6 and the one at y 9 lie outside altogether
        await Assert.That(drawing.Strokes(Colors[0]).Single()).IsEqualTo(((150, 350), (650, 350)));
        await Assert.That(drawing.Clips.Count).IsEqualTo(1);
    }

    [Test]
    public async Task ABubble()
    {
        var plot = $"""
                    <c:bubbleChart><c:varyColors val="0"/>
                    <c:ser><c:idx val="0"/><c:order val="0"/>{Properties(Solid(Colors[0]))}
                    <c:xVal><c:numRef><c:numCache>{Cache("2 3.9 9")}</c:numCache></c:numRef></c:xVal>
                    <c:yVal><c:numRef><c:numCache>{Cache("2 2 2")}</c:numCache></c:numRef></c:yVal>
                    <c:bubbleSize><c:numRef><c:numCache>{Cache("1 1 1")}</c:numCache></c:numRef></c:bubbleSize>
                    </c:ser>
                    <c:bubbleScale val="100"/><c:axId val="1"/><c:axId val="2"/></c:bubbleChart>
                    """;
        var drawing = Draw(Space(plot, scatterAxes));

        await Assert.That(Shown(drawing)).IsEqualTo("200,200 300,300 | 390,200 450,300");
    }

    // PowerPoint cuts an outline at the axis too, half of it lying under the plot
    [Test]
    public async Task AnOutline()
    {
        var drawing = Draw(Space(Bars(Series(0, "2", properties: $"{Solid(Colors[0])}<a:ln w=\"76200\">{Solid(Colors[1])}</a:ln>"))));

        await Assert.That(drawing.Clips.Count).IsEqualTo(1);
    }

    [Test]
    public async Task AStockChart()
    {
        var plot = $"<c:stockChart>{LineSeries(0, "5")}{LineSeries(1, "1")}{LineSeries(2, "3")}<c:hiLowLines>{Properties($"<a:ln w=\"25400\">{Solid("FF00FF")}</a:ln>")}</c:hiLowLines><c:axId val=\"1\"/><c:axId val=\"2\"/></c:stockChart>";
        var drawing = Draw(Space(plot));
        var line = drawing.Shapes.Single(_ => _.Shape.LineColorHex == "FF00FF");

        await Assert.That(drawing.Clips.ContainsKey(line)).IsTrue();
    }

    [Test]
    [Arguments("2 3", "col")]
    [Arguments("0 4", "col")]
    [Arguments("2 3", "bar")]
    public async Task WhatStaysInside_IsNotClipped(string points, string direction)
    {
        var drawing = Draw(Space(Bars(Series(0, points), direction: direction), direction == "bar" ? across : null));

        await Assert.That(drawing.Clips).IsEmpty();
    }

    // A label is set by its value and then kept inside the chart, however far out that lies
    [Test]
    [Arguments("5")]
    [Arguments("900")]
    [Arguments("1E200")]
    public async Task ALabelOverTheChart(string value)
    {
        var label = Draw(Space(Bars(Series(0, value, labels)))).Labels.Single();

        await Assert.That(label.Y).IsBetween(0, 2);
        await Assert.That(label.CentreX).IsEqualTo(250).Within(0.1f);
    }

    [Test]
    public async Task ALabelBesideTheChart()
    {
        var label = Draw(Space(Bars(Series(0, "900", labels), direction: "bar"), across)).Labels.Single();

        await Assert.That(label.X + label.Width).IsBetween(498, 500);
        await Assert.That(label.CentreY).IsEqualTo(250).Within(0.1f);
    }

    [Test]
    [Arguments("900", 0, 2)]
    [Arguments("-900", 486, 500)]
    public async Task ALinesLabel(string value, int from, int to)
    {
        var label = Draw(Space(Lines(LineSeries(0, value, labels)))).Labels.Single();

        await Assert.That(label.Y).IsBetween(from, to);
        await Assert.That(label.Y + label.Height).IsLessThanOrEqualTo(500);
    }

    [Test]
    public async Task LabelsStandOverEveryBar()
    {
        var measurer = LayoutTestFonts.Measurer;
        List<string> order = [];
        var items = new ChartComposer(measurer, (_, x, y, width, height, _) => [new PlacedShape(x, y, width, height, new() {WidthPoints = width, HeightPoints = height, FillColorHex = "label"})])
            .Compose(Read(Space(Bars(Series(0, "1 2", labels) + Series(1, "2 1", labels), "stacked"))), 0, 0, 500, 500);
        order.AddRange(items.OfType<PlacedShape>().Select(_ => _.Shape.FillColorHex == "label" ? "label" : "bar"));

        await Assert.That(string.Join(' ', order)).IsEqualTo("bar bar bar bar label label label label");
    }

    [Test]
    public async Task InHtml()
    {
        // back-to-school-planner's chart ends its axis at 1
        var html = Html(_ => _.Replace("<c:max val=\"1\"/>", "<c:max val=\"0.01\"/>"));

        await Assert.That(html).Contains("overflow=\"hidden\"");
    }

    // An inline chart's shapes are composed at the line's place as first set, and move with the line
    [Test]
    public async Task InALine()
    {
        var width = 200f;
        var paragraph = new ParagraphElement
        {
            Runs =
            [
                new()
                {
                    Text = "",
                    Properties = new(),
                    InlineChart = Read(Space(Bars(Series(0, "9")))),
                    InlineImageWidthPoints = width,
                    InlineImageHeightPoints = 100
                }
            ],
            Properties = new()
            {
                Alignment = TextAlignment.Right,
                SpacingBeforePoints = 30
            }
        };
        var page = new PageSettings
        {
            WidthPoints = 500,
            HeightPoints = 500,
            MarginLeft = 50,
            MarginRight = 50,
            MarginTop = 50,
            MarginBottom = 50,
            VerticalAlignment = PageVerticalAlignment.Bottom
        };
        var laidOut = new Fragmenter(LayoutTestFonts.Measurer).Layout([paragraph], page);
        var image = laidOut.Pages[0].Items.OfType<PlacedLine>().SelectMany(_ => _.Images).Single();
        var group = image.Composed!.OfType<PlacedClipGroup>().Single();
        var bar = group.Items.Single();

        // The page's text stands at its foot, moved there once laid out. The plot is the middle 80% of
        // the chart, and the bar reaches 9 fourths of it up
        await Assert.That(image.Y).IsGreaterThan(300);
        await Assert.That((group.X, group.Y)).IsEqualTo((image.X + 20, image.Y + 10));
        await Assert.That(bar.X).IsEqualTo(image.X + 20).Within(0.1f);
        await Assert.That(bar.Y).IsEqualTo(image.Y - 90).Within(0.1f);
    }

    static string Html(Func<string, string> change) =>
        ExcelConverter.ConvertToHtml(new MemoryStream(ChartPackage.Change("excel/back-to-school-planner/input.xlsx", change)));

    // The part of each shape that shows: its box, cut to its clip's
    static string Shown(ChartDrawing drawing) =>
        string.Join(
            " | ",
            drawing.Shapes.Select(_ =>
            {
                var (left, top, right, bottom) = (_.X, _.Y, _.X + _.Width, _.Y + _.Height);
                if (drawing.Clips.TryGetValue(_, out var clip))
                {
                    left = Math.Max(left, clip.X);
                    top = Math.Max(top, clip.Y);
                    right = Math.Min(right, clip.X + clip.Width);
                    bottom = Math.Min(bottom, clip.Y + clip.Height);
                }

                return $"{left:0},{top:0} {right:0},{bottom:0}";
            }));
}
