using static ChartXml;

/// <summary>
/// What a chart's parts are filled with when it is not one colour. Each column, slice, area, bubble, marker
/// and legend key takes the whole gradient or picture over a box of its own, and a pattern is laid from the
/// page's corner: read off PowerPoint 16's pictures of 76 charts (2026-12-24). They were painted in an accent
/// colour, and the plot and the chart behind them not at all.
/// </summary>
public class ChartPaintTests
{
    const string gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>";

    const string pattern = "<a:pattFill prst=\"wdUpDiag\"><a:fgClr><a:srgbClr val=\"FF0000\"/></a:fgClr><a:bgClr><a:srgbClr val=\"FFFF00\"/></a:bgClr></a:pattFill>";

    const string picture = "<a:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rIdFill\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>";

    const string legend = "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>";

    static readonly Func<string, string>[] plots =
    [
        _ => Bars(Series(0, "2 3", properties: _)),
        _ => Areas(Series(0, "2 3", properties: _)),
        _ => Pie(Series(0, "2 3", "<c:dPt><c:idx val=\"1\"/><c:spPr>" + _ + "</c:spPr></c:dPt><c:dPt><c:idx val=\"0\"/><c:spPr>" + _ + "</c:spPr></c:dPt>", categories: Categories(["One", "Two"]))),
        _ => Pie(Series(0, "2 3", properties: _), "doughnutChart").Replace("varyColors val=\"1\"", "varyColors val=\"0\""),
        _ => $"<c:radarChart><c:radarStyle val=\"filled\"/><c:varyColors val=\"0\"/>{Series(0, "2 3 1", properties: _)}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>",
        _ => $"<c:bubbleChart><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:spPr>{_}</c:spPr><c:xVal><c:numLit>{Cache("1 2")}</c:numLit></c:xVal><c:yVal><c:numLit>{Cache("1 2")}</c:numLit></c:yVal><c:bubbleSize><c:numLit>{Cache("1 2")}</c:numLit></c:bubbleSize></c:ser><c:axId val=\"1\"/><c:axId val=\"2\"/></c:bubbleChart>"
    ];

    [Test]
    [Arguments(0, 2)]
    [Arguments(1, 1)]
    [Arguments(2, 2)]
    [Arguments(3, 2)]
    [Arguments(4, 1)]
    [Arguments(5, 2)]
    public async Task ASeriesGradient_FillsEachShapeAndItsKey(int plot, int shapes)
    {
        var axes = plot == 5
            ? ValueAxis(extra: "<c:axPos val=\"b\"/>", id: "1") + ValueAxis()
            : null;
        var drawing = Draw(Space(plots[plot](gradient), axes, legend));
        var filled = drawing.Shapes.Where(_ => _.Shape.Gradient != null).ToList();

        // Some of the kinds key each point
        await Assert.That(filled.Count).IsGreaterThan(shapes);
        await Assert.That(filled.Count).IsEqualTo(drawing.Shapes.Count);
        foreach (var shape in filled)
        {
            await Assert.That(shape.Shape.Gradient!.StartColorHex).IsEqualTo("FF0000");
            await Assert.That(shape.Shape.Gradient!.DirectionDegrees).IsEqualTo(90);
        }
    }

    // Two colours are mixed as light and eased, as they are everywhere else (GradientBlend)
    [Test]
    public async Task ATwoColourGradient_IsBlendedAsOfficeDoes()
    {
        var drawing = Draw(Space(Bars(Series(0, "2", properties: gradient))));
        var stops = drawing.Shapes.Single().Shape.Gradient!.AllStops;

        await Assert.That(stops.Single(_ => _.Position == 0.5).ColorHex).IsEqualTo("BA00BA");
    }

    [Test]
    public async Task APattern_FillsColumnsAndTheirKey()
    {
        var drawing = Draw(Space(Bars(Series(0, "2 3", properties: pattern)), chart: legend));

        await Assert.That(drawing.Shapes.Count).IsEqualTo(3);
        foreach (var shape in drawing.Shapes)
        {
            await Assert.That(shape.Shape.Pattern!.Preset).IsEqualTo("wdUpDiag");
            await Assert.That(shape.Shape.Pattern!.ForeColorHex).IsEqualTo("FF0000");
        }
    }

    [Test]
    public async Task APointsGradient_StandsOverItsSeriesColour()
    {
        var drawing = Draw(Space(Bars(Series(0, "2 3 1", $"<c:dPt><c:idx val=\"1\"/>{Properties(gradient)}</c:dPt>"))));

        await Assert.That(drawing.Shapes.Select(_ => _.Shape.Gradient != null)).IsEquivalentTo([false, true, false]);
        await Assert.That(drawing.Shapes[1].Height).IsEqualTo(300f).Within(0.01f);
    }

    [Test]
    public async Task TheChartAndItsPlot_TakeAGradient()
    {
        var chart = Space(Bars(Series(0, "2")))
            .Replace("</c:plotArea>", Properties(gradient) + "</c:plotArea>")
            .Replace("<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>", Properties(gradient));
        var filled = Draw(chart).Shapes.Where(_ => _.Shape.Gradient != null).ToList();

        await Assert.That(filled.Select(_ => _.Width)).IsEquivalentTo([500f, 400f]);
    }

    [Test]
    public async Task AMarker_TakesAGradient()
    {
        var marker = $"<c:marker><c:symbol val=\"square\"/><c:size val=\"20\"/>{Properties(gradient)}</c:marker>";
        var drawing = Draw(Space(Lines(LineSeries(0, "1 2 3", marker))));

        await Assert.That(drawing.Shapes.Count(_ => _.Shape.Gradient != null && _.Width == 20f)).IsEqualTo(3);
    }

    // No painter strokes with a gradient: a line of one takes the colour that stands for it, at its own width
    [Test]
    public async Task ALineOfAGradient_TakesOneColour()
    {
        var series = Series(0, "1 2 3", "<c:marker><c:symbol val=\"none\"/></c:marker>", $"<a:ln w=\"127000\">{gradient}</a:ln>", after: "<c:smooth val=\"0\"/>");
        var lines = Draw(Space(Lines(series))).Shapes;

        await Assert.That(lines.Select(_ => _.Shape.LineWidthPoints).Distinct()).IsEquivalentTo([(double?) 10]);
        await Assert.That(lines[0].Shape.LineColorHex).IsNotEqualTo("4472C4");
    }

    // Bars, cut at the plot's edge for their outlines, and their keys
    [Test]
    public async Task APicture_FillsColumns()
    {
        var png = TestDeck.Png(4, 4);
        var bytes = ChartPackage.Change("word/chart_anchored/input.docx", _ => Regex.Replace(_, "(<c:ser>.*?<c:spPr>)<a:solidFill>.*?</a:solidFill>", $"$1{picture}<a:ln w=\"25400\">{Solid("123456")}</a:ln>", RegexOptions.Singleline), png);
        var document = DocumentConverter.Parse(new MemoryStream(bytes), null, false);
        var items = new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages[0]
            .Items
            .SelectMany(_ => _ is PlacedClipGroup clip ? clip.Items : [_])
            .ToList();
        var pictures = items.OfType<PlacedImage>().ToList();
        var outlines = items.OfType<PlacedShape>().Where(_ => _.Shape is {FillColorHex: null, LineColorHex: "123456"}).ToList();

        await Assert.That(pictures.Count).IsGreaterThan(4);
        await Assert.That(pictures.All(_ => _.Data!.SequenceEqual(png))).IsTrue();
        await Assert.That(outlines.Count(_ => pictures.Any(image => image.X == _.X && image.Height == _.Height))).IsEqualTo(pictures.Count);
    }

    // The box a slice's picture is stretched over is the slice's, not the pie's
    [Test]
    public async Task APictureInASlice_IsStretchedOverTheSlice()
    {
        var model = Read(Space(Pie(Series(0, "1 1"))));
        var fill = new ChartPaint((string?) null)
        {
            Picture = new([], "image/png")
        };
        var drawing = ChartDrawing.Of(
            model with
            {
                Series =
                [
                    model.Series[0] with
                    {
                        Points = new Dictionary<int, ChartPoint>
                        {
                            [0] = new(fill, false, null)
                        }
                    }
                ]
            },
            500,
            500);
        var slice = drawing.Shapes.Single(_ => _.Shape.ImageData != null);

        await Assert.That(slice.Height).IsEqualTo(slice.Width * 2).Within(0.1f);
        await Assert.That(slice.Shape.Subpaths![0].Max(_ => _.X)).IsEqualTo(1).Within(1e-6);
    }

    [Test]
    public async Task InHtml_EachIsWrittenAsAShapesFillIs()
    {
        string Html(string fill) =>
            DocumentConverter.ConvertToHtml(new MemoryStream(ChartPackage.Change("word/chart_column_line/input.docx", _ => Regex.Replace(_, "(<c:ser>.*?<c:spPr>)<a:solidFill>.*?</a:solidFill>", "$1" + fill, RegexOptions.Singleline), TestDeck.Png(4, 4))));

        var blended = Html(gradient);
        var ids = Regex.Matches(blended, "<linearGradient id=\"([^\"]+)\"").Select(_ => _.Groups[1].Value).ToList();
        await Assert.That(ids.Count).IsGreaterThan(4);
        await Assert.That(ids.Distinct().Count()).IsEqualTo(ids.Count);
        await Assert.That(ids.All(_ => blended.Contains($"fill=\"url(#{_})\""))).IsTrue();

        await Assert.That(Regex.Matches(Html(pattern), "<pattern id=\"([^\"]+)\"").Count).IsEqualTo(ids.Count);
        await Assert.That(Regex.Matches(Html(picture), "<image href=\"data:image/png").Count).IsEqualTo(ids.Count);
    }
}
