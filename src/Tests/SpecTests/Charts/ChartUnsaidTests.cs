using C = OfficeOpenXml.Drawing.Charts;
using static ChartStyleTests;
using static ChartXml;

/// <summary>
/// Charts that say little or nothing of how they look, read and drawn: each thing the file leaves out is its style's
/// (<see cref="ChartStyleTests"/>). Every expectation is what PowerPoint 16 drew (2026-12-27), and Word 16 and Excel
/// 16 where they were asked.
/// </summary>
public class ChartUnsaidTests
{
    const string red = "FF0000";

    static readonly string redLine = $"<a:ln>{Solid(red)}</a:ln>";

    const string names = "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>";

    const string grids = "<c:majorGridlines/><c:minorGridlines/>";

    static string Axes(string value = "") =>
        $"""
         <c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
         <c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/>{value}<c:crossAx val="1"/></c:valAx>
         """;

    // A chart with its style and its plots and nothing else, on a slide unless told otherwise
    static ChartModel Of(string plots, string style = "", bool onSlide = true, string? axes = null, string chart = "", string after = "") =>
        new ChartReader(null, null, onSlide: onSlide).Read(new C.ChartSpace(
            $"""
             <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">
               {style}
               <c:chart>
                 <c:autoTitleDeleted val="1"/>
                 {chart}
                 <c:plotArea>{plots}{axes ?? Axes()}</c:plotArea>
                 {after}
               </c:chart>
             </c:chartSpace>
             """))!;

    static ChartDrawing Drawn(ChartModel chart) =>
        ChartDrawing.Of(chart, 400, 300);

    static string Named(int style) => $"<c:style val=\"{style}\"/>";

    static string Plain(int index, string points, string extra = "", string look = "", string after = "<c:smooth val=\"0\"/>") =>
        Series(index, points, extra, look, after: after);

    static string Point(int index, string content) => $"<c:dPt><c:idx val=\"{index}\"/>{content}</c:dPt>";

    static string Fills(IEnumerable<PlacedShape> shapes) =>
        string.Join(' ', shapes.Select(_ => _.Shape.FillColorHex ?? "none"));

    static string Marker(ChartMarker? marker) =>
        marker == null ? "none" : $"{marker.Symbol} {marker.SizePoints}, {marker.Fill?.ColorHex ?? "none"}, {Line(marker.Line)}";

    // An Office 2010 file has its style twice, a hundred higher for those that read it; and one of no such number is 2
    [Test]
    [Arguments("<c:style val=\"34\"/>", "2F528F 0.5")]
    [Arguments("<mc:AlternateContent><mc:Choice Requires=\"c14\"><c14:style val=\"134\"/></mc:Choice><mc:Fallback><c:style val=\"34\"/></mc:Fallback></mc:AlternateContent>", "2F528F 0.5")]
    [Arguments("<mc:AlternateContent><mc:Choice Requires=\"c14\"><c14:style val=\"134\"/></mc:Choice></mc:AlternateContent><c:style val=\"2\"/>", "2F528F 0.5")]
    [Arguments("<c:style val=\"49\"/>", "none")]
    [Arguments("<c:style val=\"0\"/>", "none")]
    [Arguments("", "none")]
    public async Task ItsStyle(string style, string outline) =>
        await Assert.That(Line(Of(Bars(Plain(0, "1 2 3")), style).Series[0].Line)).IsEqualTo(outline);

    // A line has a line and markers, each in its series' colour, and the symbols go by its index in the chart
    [Test]
    [Arguments(2, "4472C4 1.5 round", "diamond 5, 4472C4, 4472C4 0.5", "ED7D31 1.5 round", "square 5, ED7D31, ED7D31 0.5")]
    [Arguments(10, "4472C4 2.5 round", "diamond 7, 4472C4, 4472C4 0.5", "ED7D31 2.5 round", "square 7, ED7D31, ED7D31 0.5")]
    [Arguments(26, "4472C4 3.5 round", "diamond 9, 4472C4, 4472C4 0.5", "ED7D31 3.5 round", "square 9, ED7D31, ED7D31 0.5")]
    [Arguments(35, "3B64AD 2.5 round", "diamond 7, 3B64AD, 3B64AD 0.5", "8FA2D4 2.5 round", "square 7, 8FA2D4, 8FA2D4 0.5")]
    public async Task ALineChart(int style, string firstLine, string firstMarker, string secondLine, string secondMarker)
    {
        var chart = Of(Lines(Plain(0, "1 2 3") + Plain(1, "3 2 1")), Named(style));

        await Assert.That(Line(chart.Series[0].Line)).IsEqualTo(firstLine);
        await Assert.That(Marker(chart.Series[0].Marker)).IsEqualTo(firstMarker);
        await Assert.That(Line(chart.Series[1].Line)).IsEqualTo(secondLine);
        await Assert.That(Marker(chart.Series[1].Marker)).IsEqualTo(secondMarker);
        await Assert.That(chart.Series[0].Fill).IsNull();
    }

    // Scatter, stock and unfilled radar charts are lines too, but not a filled radar's or a 3-D line's
    [Test]
    [Arguments("<c:scatterChart><c:scatterStyle val=\"lineMarker\"/>", "scatterChart", "4472C4 1.5 round", "diamond")]
    [Arguments("<c:stockChart>", "stockChart", "4472C4 1.5 round", "diamond")]
    [Arguments("<c:radarChart><c:radarStyle val=\"standard\"/>", "radarChart", "4472C4 1.5 round", "diamond")]
    [Arguments("<c:radarChart><c:radarStyle val=\"filled\"/>", "radarChart", "none", null)]
    [Arguments("<c:line3DChart><c:grouping val=\"standard\"/>", "line3DChart", "none", null)]
    [Arguments("<c:areaChart><c:grouping val=\"standard\"/>", "areaChart", "none", null)]
    public async Task WhichChartsAreLines(string start, string end, string line, string? symbol)
    {
        var plot = $"{start}<c:varyColors val=\"0\"/>{Plain(0, "1 2 3")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:{end}>";
        var series = Of(plot).Series[0];

        await Assert.That(Line(series.Line)).IsEqualTo(line);
        await Assert.That(series.Marker?.Symbol).IsEqualTo(symbol);
        await Assert.That(series.Fill?.ColorHex).IsEqualTo(symbol == null ? "4472C4" : null);
    }

    // What a c:marker says is kept, and the rest is the style's: its colour is the series' own place's, whatever its line is
    [Test]
    [Arguments("", "diamond 5, 4472C4, 4472C4 0.5")]
    [Arguments("<c:marker/>", "diamond 5, 4472C4, 4472C4 0.5")]
    [Arguments("<c:marker><c:symbol val=\"auto\"/></c:marker>", "diamond 5, 4472C4, 4472C4 0.5")]
    [Arguments("<c:marker><c:size val=\"12\"/></c:marker>", "diamond 12, 4472C4, 4472C4 0.5")]
    [Arguments("<c:marker><c:symbol val=\"circle\"/></c:marker>", "circle 5, 4472C4, 4472C4 0.5")]
    [Arguments("<c:marker><c:symbol val=\"x\"/></c:marker>", "x 5, none, 4472C4 0.5")]
    [Arguments("<c:marker><c:symbol val=\"circle\"/><c:spPr><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></c:spPr></c:marker>", "circle 5, 00FF00, 4472C4 0.5")]
    [Arguments("<c:marker><c:symbol val=\"circle\"/><c:spPr><a:noFill/><a:ln w=\"25400\"/></c:spPr></c:marker>", "circle 5, none, 4472C4 2")]
    [Arguments("<c:marker><c:symbol val=\"none\"/></c:marker>", "none")]
    public async Task AMarker(string marker, string expected)
    {
        var chart = Of(Lines(Plain(0, "1 2 3", marker, redLine)));

        await Assert.That(Marker(chart.Series[0].Marker)).IsEqualTo(expected);
        await Assert.That(chart.Series[0].Line!.ColorHex).IsEqualTo(red);
    }

    // Lines that stand alone have a square of their fill behind them where they are given one
    [Test]
    [Arguments("x", 2)]
    [Arguments("star", 2)]
    [Arguments("plus", 2)]
    [Arguments("square", 1)]
    public async Task AMarkerOfLines_StandsOnItsFill(string symbol, int shapes)
    {
        var marker = $"<c:marker><c:symbol val=\"{symbol}\"/><c:size val=\"20\"/>{Properties($"{Solid("00FF00")}<a:ln w=\"25400\">{Solid("0000FF")}</a:ln>")}</c:marker>";
        var drawn = Draw(Space(Lines(LineSeries(0, "2", marker)))).Shapes;

        await Assert.That(drawn.Count).IsEqualTo(shapes);
        await Assert.That(drawn[0].Shape.FillColorHex).IsEqualTo("00FF00");
        await Assert.That((drawn[0].Width, drawn[0].Height)).IsEqualTo((20f, 20f));
        await Assert.That(drawn[^1].Shape.LineColorHex).IsEqualTo("0000FF");
    }

    // A dash is as wide as its size and 0.18 of it high, and a dot its right half
    [Test]
    [Arguments("dash", 0, 1)]
    [Arguments("dot", 0.5, 1)]
    public async Task ADashAndADot(string symbol, double left, double right)
    {
        var shape = Draw(Space(Lines(LineSeries(0, "2", ChartXml.Marker(symbol, 50, red))))).Filled(red).Single();
        var outline = ChartDrawing.Outline(shape);

        // On its point, in the middle of the plot
        await Assert.That(outline.Min(_ => _.X)).IsEqualTo((float) (225 + left * 50)).Within(0.01f);
        await Assert.That(outline.Max(_ => _.X)).IsEqualTo((float) (225 + right * 50)).Within(0.01f);
        await Assert.That(outline.Min(_ => _.Y)).IsEqualTo(250 - 4.5f).Within(0.01f);
        await Assert.That(outline.Max(_ => _.Y)).IsEqualTo(250 + 4.5f).Within(0.01f);
    }

    // A line with a colour and no width, or a width and no colour, has the other from the style; an outline that the
    // style has none of is 0.75pt
    [Test]
    [Arguments(2, "line", "<a:ln w=\"38100\"/>", "4472C4 3 round")]
    [Arguments(2, "line", "<a:ln><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>", "FF0000 1.5 round")]
    [Arguments(2, "line", "<a:ln cap=\"flat\"/>", "4472C4 1.5")]
    [Arguments(2, "line", "<a:ln><a:noFill/></a:ln>", "none")]
    [Arguments(26, "line", "<a:ln><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>", "FF0000 3.5 round")]
    [Arguments(2, "bar", "<a:ln w=\"38100\"/>", "none")]
    [Arguments(2, "bar", "<a:ln><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>", "FF0000 0.75")]
    [Arguments(34, "bar", "<a:ln w=\"38100\"/>", "2F528F 3")]
    [Arguments(34, "bar", "<a:ln><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln>", "FF0000 0.5")]
    [Arguments(34, "bar", "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "2F528F 0.5")]
    public async Task AHalfGivenLine(int style, string kind, string look, string expected)
    {
        var series = Plain(0, "1 2 3", look: look);

        await Assert.That(Line(Of(kind == "bar" ? Bars(series) : Lines(series), Named(style)).Series[0].Line)).IsEqualTo(expected);
    }

    // The place of a series is its index, which a file can start anywhere, and how many there are the highest of them in
    // any of its plots
    [Test]
    public async Task ItsColours_GoByTheIndexes()
    {
        var chart = Of(Bars(Plain(0, "1 2 3")) + Lines(Plain(5, "3 2 1").Replace("ABC", "")));

        await Assert.That(chart.Series[0].Fill!.ColorHex).IsEqualTo("3B64AD");
        await Assert.That(chart.Overlays[0].Series[0].Line!.ColorHex).IsEqualTo("62993E");
        await Assert.That(chart.Overlays[0].Series[0].Marker!.Symbol).IsEqualTo("circle");
    }

    // The axes and gridlines are the theme's first line and nothing wider, the minor ones lighter
    [Test]
    [Arguments(2, "000000 0.5", "BCBCBC 0.5")]
    [Arguments(42, "000000 0.5", "595959 0.5")]
    public async Task ItsAxesAndGridlines(int style, string axis, string minor)
    {
        var chart = Of(Bars(Plain(0, "1 2 3")), Named(style), axes: Axes(grids));

        await Assert.That(Line(chart.CategoryAxis!.Line)).IsEqualTo(axis);
        await Assert.That(Line(chart.ValueAxis!.Line)).IsEqualTo(axis);
        await Assert.That(Line(chart.ValueAxis.MajorGridlines)).IsEqualTo(axis);
        await Assert.That(Line(chart.ValueAxis.MinorGridlines)).IsEqualTo(minor);
    }

    // On a slide it stands on the slide, and on white in Word and Excel, and an outline of a colour alone is as thin as
    // the theme's first
    [Test]
    [Arguments(2, true, "none, none", "none")]
    [Arguments(2, false, "FFFFFF, 898989 0.5", "FFFFFF")]
    [Arguments(34, true, "FFFFFF, 898989 0.5", "E7E7E7")]
    [Arguments(42, true, "000000, none", "3F3F3F")]
    public async Task WhatItStandsOn(int style, bool onSlide, string area, string plot)
    {
        var chart = Of(Bars(Plain(0, "1 2 3")), Named(style), onSlide);

        await Assert.That(Fill(chart.Area)).IsEqualTo(area);
        await Assert.That(Fill(chart.Plot)).IsEqualTo($"{plot}, none");
        await Assert.That(chart.Text.ColorHex).IsEqualTo(style == 42 ? "FFFFFF" : "000000");
    }

    // A pie has no plot to see
    [Test]
    public async Task APie_HasNoPlot() =>
        await Assert.That(Of(Pie(Plain(0, "1 2 3")), onSlide: false, axes: "").Plot).IsEqualTo(new(null, null));

    // A radar's plot is the square its web stands in
    [Test]
    public async Task ARadarsPlot_IsASquare()
    {
        var radar = Drawn(Of($"<c:radarChart><c:radarStyle val=\"standard\"/><c:varyColors val=\"0\"/>{Plain(0, "1 2 3")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>", Named(34)));
        var plot = radar.Filled("E7E7E7").Single();

        await Assert.That(plot.Width).IsEqualTo(plot.Height).Within(0.01f);
        await Assert.That(plot.Width).IsGreaterThan(200);
    }

    // Each point of a line that varies has the stroke that ends at it in its colour, and its own marker, but only where
    // the series is the one there is
    [Test]
    public async Task ALineThatVaries()
    {
        var plot = Lines(Plain(0, "1 2 3")).Replace("<c:varyColors val=\"0\"/>", "<c:varyColors val=\"1\"/>");
        var chart = Of(plot);
        var drawing = Drawn(chart);

        await Assert.That(string.Join(' ', Enumerable.Range(0, 3).Select(_ => Line(chart.Series[0].Look(_).Line)))).IsEqualTo("4472C4 1.5 round ED7D31 1.5 round A5A5A5 1.5 round");
        await Assert.That(string.Join(' ', Enumerable.Range(0, 3).Select(_ => chart.Series[0].Look(_).Marker!.Symbol))).IsEqualTo("diamond square triangle");
        await Assert.That(drawing.Strokes("ED7D31").Count).IsEqualTo(1);
        await Assert.That(drawing.Strokes("A5A5A5").Count).IsEqualTo(1);
        await Assert.That(drawing.Strokes("4472C4").Count).IsEqualTo(0);

        var two = Of(plot.Replace("</c:ser>", "</c:ser>" + Plain(1, "3 2 1")));
        await Assert.That(two.Series[0].Look(1)).IsEqualTo(two.Series[0].Look(0));
        var combined = Of(plot + Bars(Plain(1, "3 2 1")));
        await Assert.That(combined.Series[0].Look(1)).IsEqualTo(combined.Series[0].Look(0));
    }

    // A point's own line is the stroke that ends at it, and its own marker is at it, on a smooth line as on a straight one
    [Test]
    [Arguments("<c:smooth val=\"0\"/>")]
    [Arguments("<c:smooth val=\"1\"/>")]
    public async Task APointsOwnLineAndMarker(string smooth)
    {
        var look = $"<c:marker><c:symbol val=\"circle\"/><c:size val=\"20\"/>{Properties(Solid("00FF00"))}</c:marker>{Properties($"<a:ln w=\"50800\">{Solid(red)}</a:ln>")}";
        var drawing = Draw(Space(Lines(Plain(0, "1 2 3 2", Point(2, look), after: smooth))));
        var own = drawing.Shapes.Single(_ => _.Shape is {LineColorHex: red, FillColorHex: null});
        var outline = ChartDrawing.Outline(own);

        await Assert.That(own.Shape.LineWidthPoints).IsEqualTo(4);
        await Assert.That(outline[0]).IsEqualTo((200f, 250f));
        await Assert.That(outline[^1].X).IsEqualTo(300f).Within(0.01f);
        var marker = drawing.Filled("00FF00").Single();
        await Assert.That((marker.X + marker.Width / 2, marker.Width)).IsEqualTo((300f, 20f));
        await Assert.That(drawing.Filled("4472C4").Count).IsEqualTo(3);
    }

    // As many entries as there are values, whatever the number of names: those past the last have none, and where there
    // are no names at all they are numbered
    [Test]
    [Arguments("pieChart", 3, 6, "C1 C2 C3", 6)]
    [Arguments("pieChart", 6, 3, "C1 C2 C3", 3)]
    [Arguments("pieChart", 0, 3, "1 2 3", 3)]
    [Arguments("doughnutChart", 3, 6, "C1 C2 C3", 6)]
    public async Task APiesLegend(string kind, int named, int values, string texts, int keys)
    {
        var categories = named == 0 ? "" : Categories(Enumerable.Range(1, named).Select(_ => $"C{_}"));
        var plot = Pie(Series(0, string.Join(' ', Enumerable.Repeat("1", values)), properties: "", categories: categories), kind);
        var chart = Of(plot, axes: "", after: names);
        var drawing = Drawn(chart);

        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => _.Length > 0))).IsEqualTo(texts);
        await Assert.That(drawing.Shapes.Count(_ => _.Width < 12)).IsEqualTo(keys);
        await Assert.That(chart.Series[0].Points.Count).IsEqualTo(values);
    }

    // The legend of one series lists its points where one of them has a look of its own
    [Test]
    [Arguments("<c:spPr/>", "C1 C2 C3")]
    [Arguments("<c:marker><c:symbol val=\"circle\"/></c:marker>", "C1 C2 C3")]
    [Arguments("<c:explosion val=\"0\"/>", "S0")]
    public async Task ALegendOfPoints(string look, string listed)
    {
        var bars = Bars(Series(0, "1 2 3", Point(1, look), "", Categories(["C1", "C2", "C3"])));

        await Assert.That(string.Join(' ', Drawn(Of(bars, axes: Axes().Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>"), after: names)).Texts)).IsEqualTo(listed);
    }

    // The series' lines and markers, over them the lines from the highest value to the lowest, and over both the bars
    [Test]
    [Arguments(2, "FFFFFF F9F9F9", "3F3F3F", "000000")]
    [Arguments(43, "E3E6F2", "203A68", "FFFFFF")]
    public async Task AStockChartsOrder(int style, string up, string down, string between)
    {
        var stock = $"<c:stockChart>{Plain(0, "1 3")}{Plain(1, "4 4")}{Plain(2, "0 0")}{Plain(3, "3 1")}<c:hiLowLines/><c:upDownBars><c:upBars/><c:downBars/></c:upDownBars><c:axId val=\"1\"/><c:axId val=\"2\"/></c:stockChart>";
        var shapes = Drawn(Of(stock, Named(style), axes: Axes().Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>"))).Shapes;
        var chart = Of(stock, Named(style));

        await Assert.That(up).Contains(chart.UpDownBars!.Up.FillHex!);
        await Assert.That(shapes[^2].Shape.FillColorHex).IsEqualTo(chart.UpDownBars.Up.FillHex);
        await Assert.That(shapes[^1].Shape.FillColorHex).IsEqualTo(down);
        await Assert.That(shapes.Skip(shapes.Count - 4).Take(2)).All(_ => _.Shape.FillColorHex == null && _.Shape.LineColorHex == between);
        await Assert.That(shapes.Take(shapes.Count - 4).Any(_ => _.Shape.LineColorHex == between)).IsFalse();

        // The last series' marker, an x
        await Assert.That(shapes[^5].Shape.LineColorHex).IsEqualTo(chart.Series[3].Marker!.Line!.ColorHex);
    }

    // A series that has a line goes under the high-low lines and the bars with its markers, and one that has none has
    // its markers over them
    [Test]
    [Arguments("", "line bar 000001 000002 000003")]
    [Arguments("1", "000001 line bar 000002 000003")]
    [Arguments("2", "000002 line bar 000001 000003")]
    [Arguments("1 3", "000001 000003 line bar 000002")]
    [Arguments("1 2 3", "000001 000002 000003 line bar")]
    public async Task AStockChartsSeries_LieByTheirLines(string lined, string order)
    {
        var series = string.Concat(new[] {"4 4", "1 1", "3 3"}.Select((points, index) =>
        {
            var line = lined.Contains($"{index + 1}") ? Solid($"00000{index + 1}") : "<a:noFill/>";
            return Series(index, points, ChartXml.Marker("circle", 9, $"00000{index + 1}"), $"<a:ln w=\"12700\">{line}</a:ln>");
        }));
        var highLow = $"<c:hiLowLines><c:spPr><a:ln w=\"12700\">{Solid("0000FF")}</a:ln></c:spPr></c:hiLowLines>";
        var bars = $"<c:upDownBars><c:upBars/><c:downBars><c:spPr>{Solid("00FF00")}</c:spPr></c:downBars></c:upDownBars>";
        var shapes = Draw(Space($"<c:stockChart>{series}{highLow}{bars}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:stockChart>")).Shapes;

        var names = new Dictionary<string, string> {["0000FF"] = "line", ["00FF00"] = "bar"};
        var colors = shapes
            .Select(_ => _.Shape.FillColorHex ?? _.Shape.LineColorHex ?? "")
            .Where(_ => names.ContainsKey(_) || _.StartsWith("00000", StringComparison.Ordinal))
            .Select(_ => names.GetValueOrDefault(_, _))
            .Distinct();
        await Assert.That(string.Join(' ', colors)).IsEqualTo(order);
    }

    // A plot that has no series is as one that is not there: the chart is what the next one makes it
    [Test]
    public async Task APlotOfNoSeries_IsPassedOver()
    {
        var chart = Of(Bars("") + Lines(Plain(0, "1 2 3")));

        await Assert.That(chart.Kind).IsEqualTo(ChartKind.Line);
        await Assert.That(chart.Overlays.Count).IsEqualTo(0);
        await Assert.That(Of("<c:barChart/>")).IsNull();
    }

    // A 3-D chart without a view is in perspective, and one with a view has 0 for each angle left out of it and its axes
    // at right angles
    [Test]
    [Arguments("bar", "", 15, 20, false, 30)]
    [Arguments("bar", "<c:view3D/>", 0, 0, true, 30)]
    [Arguments("bar", "<c:view3D><c:rotX val=\"40\"/></c:view3D>", 40, 0, true, 30)]
    [Arguments("bar", "<c:view3D><c:rotY val=\"40\"/></c:view3D>", 0, 40, true, 30)]
    [Arguments("bar", "<c:view3D><c:rAngAx val=\"0\"/><c:perspective val=\"80\"/></c:view3D>", 0, 0, false, 80)]
    [Arguments("pie", "", 15, 0, false, 30)]
    [Arguments("pie", "<c:view3D><c:rotY val=\"40\"/></c:view3D>", 0, 40, false, 30)]
    [Arguments("surface", "", 15, 20, false, 30)]
    public async Task ItsView(string kind, string view, double tilt, double turn, bool rightAngles, double perspective)
    {
        var plot = kind switch
        {
            "pie" => Pie(Plain(0, "1 2 3"), "pie3DChart"),
            "surface" => $"<c:surfaceChart>{Plain(0, "1 2 3")}{Plain(1, "1 2 3")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:surfaceChart>",
            _ => Bars(Plain(0, "1 2 3")).Replace("barChart", "bar3DChart")
        };
        var read = Of(plot, chart: view).View3D!;

        await Assert.That((read.RotateX, read.RotateY, read.RightAngleAxes, read.Perspective)).IsEqualTo((tilt, turn, rightAngles, perspective));
    }

    // A floor is outlined and a wall is not, and each has the fill of its own
    [Test]
    [Arguments("", "none, 898989 0.5", "none, none", "none, none")]
    [Arguments("floor", "FF0000, 898989 0.5", "none, none", "none, none")]
    [Arguments("sideWall", "none, 898989 0.5", "FF0000, none", "none, none")]
    [Arguments("backWall", "none, 898989 0.5", "none, none", "FF0000, none")]
    public async Task ItsFloorAndWalls(string filled, string floor, string side, string back)
    {
        var own = filled.Length == 0 ? "" : $"<c:{filled}><c:thickness val=\"0\"/>{Properties(Solid(red))}</c:{filled}>";
        var chart = Of(Bars(Plain(0, "1 2 3")).Replace("barChart", "bar3DChart"), chart: "<c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/></c:view3D>" + own);

        await Assert.That(Fill(chart.View3D!.Floor)).IsEqualTo(floor);
        await Assert.That(Fill(chart.View3D.SideWall)).IsEqualTo(side);
        await Assert.That(Fill(chart.View3D.BackWall)).IsEqualTo(back);

        // Each is lit from its own side, so that no two are the same shade
        var lit = Drawn(chart).Faces(red).Select(_ => _.Shape.FillColorHex).ToList();
        await Assert.That(lit.Count).IsEqualTo(filled.Length == 0 ? 0 : 1);
    }

    // The bands are in the colours of so many series, and a legend lists all of them
    [Test]
    [Arguments(2, 4, "", "FFC000 A5A5A5 ED7D31 4472C4", "none")]
    [Arguments(2, 6, "", "62993E 5089BC E2AA00 929292 D26E2A 3B64AD", "none")]
    [Arguments(3, 5, "", "BAC4E2 8FA2D4 4472C4 3B64AD 315493", "none")]
    [Arguments(35, 5, "", "BAC4E2 8FA2D4 4472C4 3B64AD 315493", "2F528F")]
    [Arguments(2, 4, "<c:wireframe val=\"1\"/>", "none none none none", "FFC000 A5A5A5 ED7D31 4472C4")]
    public async Task ASurfacesBands(int style, int bands, string wireframe, string fills, string lines)
    {
        var surface = $"<c:surfaceChart>{wireframe}{Plain(0, $"0 {bands} 0")}{Plain(1, $"{bands} 0 1")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:surfaceChart>";
        var bounds = $"<c:scaling><c:max val=\"{bands}\"/><c:min val=\"0\"/></c:scaling>";
        var axes = Axes($"{Properties($"<a:ln>{NoFill}</a:ln>")}<c:majorUnit val=\"1\"/>").Replace("<c:axId val=\"2\"/><c:scaling/>", $"<c:axId val=\"2\"/>{bounds}");
        var chart = Of(surface, Named(style), axes: axes, chart: "<c:view3D><c:rotX val=\"90\"/><c:rotY val=\"0\"/><c:rAngAx val=\"0\"/></c:view3D>", after: names);
        var keys = Drawn(chart).Shapes.Where(_ => _.Width < 12 && Math.Abs(_.Width - _.Height) < 0.001f).ToList();

        await Assert.That(Fills(keys)).IsEqualTo(fills);
        await Assert.That(string.Join(' ', keys.Select(_ => _.Shape.LineColorHex ?? "none").Distinct())).IsEqualTo(lines);
    }
}
