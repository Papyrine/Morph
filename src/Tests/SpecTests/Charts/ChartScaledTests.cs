using static ChartXml;

/// <summary>
/// A chart on a sheet printed smaller than life is the same chart smaller: its text, lines, markers and every distance
/// in it shrink with its box.
/// </summary>
public class ChartScaledTests
{
    static readonly string line = $"<c:spPr><a:ln w=\"38100\">{Solid("7030A0")}</a:ln></c:spPr>";

    static readonly string values = $"<c:dLbls>{line}<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"1\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";

    static readonly string marker = $"<c:marker><c:symbol val=\"square\"/><c:size val=\"12\"/>{line}</c:marker>";

    static readonly string title = $"<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Title</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/>{line}</c:title>";

    static readonly string names = Categories(["Alpha bravo charlie", "Delta", "Echo"]);

    static string Axes(string depth = "") =>
        CategoryAxis("", title + line, labels: true) + ValueAxis("", $"<c:majorGridlines>{line}</c:majorGridlines>{title}{line}", labels: true) + depth;

    static string Plots(string kind)
    {
        var columns = Series(0, "1 2 3", values, $"{Solid("FF0000")}<a:ln w=\"25400\">{Solid("000000")}</a:ln>", names);
        var lines = LineSeries(1, "3 1 2", marker + values, names);
        var prices = LineSeries(0, "5 6 7") + LineSeries(1, "2 3 1") + LineSeries(2, "4 4 5");
        return kind switch
        {
            "columns" => Bars(columns),
            "bars" => Bars(columns, direction: "bar"),
            "combination" => Bars(columns) + Lines(lines).Replace("<c:axId val=\"2\"/>", "<c:axId val=\"3\"/>"),
            "area" => Areas($"{Series(0, "1 2 3", values, categories: names)}<c:dropLines>{line}</c:dropLines>"),
            "stock" => $"<c:stockChart>{prices}<c:hiLowLines>{line}</c:hiLowLines><c:upDownBars><c:gapWidth val=\"100\"/><c:upBars>{line}</c:upBars><c:downBars>{line}</c:downBars></c:upDownBars><c:axId val=\"1\"/><c:axId val=\"2\"/></c:stockChart>",
            "scatter" => Scatter(ScatterSeries(0, "1,2 2,1 3,4").Replace("<c:marker><c:symbol val=\"none\"/></c:marker>", marker + values)),
            "bubble" => $"<c:bubbleChart>{ScatterSeries(0, "1,2 2,1 3,4").Replace("<c:smooth val=\"0\"/>", $"<c:bubbleSize><c:numRef><c:numCache>{Cache("1 2 3")}</c:numCache></c:numRef></c:bubbleSize>").Replace("<c:marker><c:symbol val=\"none\"/></c:marker>", values)}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:bubbleChart>",
            "pie" => Pie(Series(0, "1 2 3", values, categories: names)),
            "doughnut" => Pie(Series(0, "1 2 3", values, categories: names), "doughnutChart", "<c:holeSize val=\"50\"/>"),
            "pie of pie" => Pie(Series(0, "5 4 3 1 1", categories: names), "ofPieChart", $"<c:ofPieType val=\"pie\"/><c:serLines>{line}</c:serLines>"),
            "radar" => $"<c:radarChart><c:radarStyle val=\"marker\"/>{LineSeries(0, "1 2 3", marker + values, names)}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>",
            "depth" => Bars(columns + Series(1, "3 2 1", categories: names), "standard").Replace("barChart>", "bar3DChart>").Replace("</c:bar3DChart>", "<c:axId val=\"4\"/></c:bar3DChart>"),
            _ => Pie(columns, "pie3DChart")
        };
    }

    [Test]
    [Arguments("columns")]
    [Arguments("bars")]
    [Arguments("combination")]
    [Arguments("area")]
    [Arguments("stock")]
    [Arguments("scatter")]
    [Arguments("bubble")]
    [Arguments("pie")]
    [Arguments("doughnut")]
    [Arguments("pie of pie")]
    [Arguments("radar")]
    [Arguments("depth")]
    [Arguments("pie in depth")]
    public async Task AtHalfTheSize_EverythingIsHalf(string kind)
    {
        var second = kind == "combination" ? ValueAxis("", line, labels: true, id: "3", position: "r").Replace("</c:valAx>", "<c:crosses val=\"max\"/></c:valAx>") : "";
        var depth = kind == "depth" ? "<c:serAx><c:axId val=\"4\"/><c:scaling/><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"1\"/></c:serAx>" : "";
        var legend = $"<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/>{line}</c:legend>";
        var view = kind.EndsWith("depth", StringComparison.Ordinal) ? "<c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:rAngAx val=\"1\"/></c:view3D>" : "";
        var chart = Read(Space(Plots(kind), Axes(second + depth), legend, view, automaticLayout: true).Replace("<c:autoTitleDeleted val=\"1\"/>", title));
        var (whole, half) = (ChartDrawing.Of(chart, 420, 300), ChartDrawing.Of(chart, 210, 150, 0.5));

        // A label is set in a box 2pt wider than it is, whatever its size, which moves the middle of that by a point
        var differences = Labels(whole)
            .Zip(Labels(half))
            .Where(_ => !Same(_.First, _.Second, 1.05))
            .Concat(Shapes(whole).Zip(Shapes(half)).Where(_ => !Same(_.First, _.Second, 0.05)));
        await Assert.That(half.Labels.Count).IsEqualTo(whole.Labels.Count);
        await Assert.That(half.Shapes.Count).IsEqualTo(whole.Shapes.Count);
        await Assert.That(string.Join('\n', differences.Select(_ => $"{Says(_.First, 1)}, not {Says(_.Second, 2)}"))).IsEqualTo("");

        static IEnumerable<(string Name, double[] Sizes)> Labels(ChartDrawing drawing) =>
            drawing.Labels.Select(_ => (_.Text, new[] {_.CentreX, _.CentreY, _.Properties.FontSizePoints}));

        static IEnumerable<(string Name, double[] Sizes)> Shapes(ChartDrawing drawing) =>
            drawing.Shapes.Select(_ => ($"{_.Shape.FillColorHex}/{_.Shape.LineColorHex}", new[] {_.X, _.Y, _.Width, _.Height, _.Shape.LineWidthPoints ?? 0}));

        static bool Same((string Name, double[] Sizes) whole, (string Name, double[] Sizes) half, double across) =>
            whole.Name == half.Name &&
            Math.Abs(whole.Sizes[0] - 2 * half.Sizes[0]) < across &&
            whole.Sizes.Zip(half.Sizes).Skip(1).All(_ => Math.Abs(_.First - 2 * _.Second) < 0.05);

        static string Says((string Name, double[] Sizes) item, double scale) =>
            string.Create(CultureInfo.InvariantCulture, $"{item.Name} {string.Join(' ', item.Sizes.Select(_ => (_ * scale).ToString("0.00", CultureInfo.InvariantCulture)))}");
    }
}
