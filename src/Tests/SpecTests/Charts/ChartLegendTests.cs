/// <summary>
/// How a legend that has not the room for its entries in a row or a column is set: in rows, wrapped, cut
/// short, and in a box of its own. Each key's left and middle is PowerPoint 16's, read off its PDF of the
/// same chart (2026-12-24), in points from the chart's top left.
/// </summary>
public class ChartLegendTests
{
    const string seriesColor = "0000FF";
    const string plotColor = "FF00FF";
    const string mixed = "HHHHHH HH HHHH H HHHHHHHH HHH";
    const string words = "Alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november";

    static ChartModel Chart(IEnumerable<string> names, ChartLegendPosition position, double size) => new()
    {
        Kind = ChartKind.Bar,
        Categories = ["1"],
        Series =
        [
            .. names.Select(_ => new ChartSeries
            {
                Name = _,
                Values = [1000],
                Fill = new(seriesColor)
            })
        ],
        Text = Text(12),
        Plot = new(new ChartPaint(plotColor), null),
        CategoryAxis = Deleted,
        ValueAxis = Deleted,
        Legend = new(position, null, Text(size))
    };

    static ChartTextStyle Text(double size) => new("Calibri", size, "000000", false, false);

    static ChartLegendPosition At(string position) => Enum.Parse<ChartLegendPosition>(position);

    static ChartAxis Deleted => new()
    {
        Deleted = true,
        Text = Text(12)
    };

    // A key is square, and a series' bar is not
    static List<(float X, float Y)> Keys(ChartDrawing drawing) =>
    [
        .. drawing.Shapes
            .Where(_ => _.Shape.FillColorHex == seriesColor && Math.Abs(_.Width - _.Height) < 0.01)
            .Select(_ => (_.X, _.Y + _.Height / 2))
    ];

    static async Task KeysAre(ChartDrawing drawing, string expected)
    {
        var keys = Keys(drawing);
        var office = expected.Split(' ').Select(_ => _.Split(',').Select(float.Parse).ToList()).ToList();
        await Assert.That(keys.Count).IsEqualTo(office.Count);
        foreach (var (key, place) in keys.Zip(office))
        {
            await Assert.That(key.X).IsEqualTo(place[0]).Within(0.35f);
            await Assert.That(key.Y).IsEqualTo(place[1]).Within(0.35f);
        }
    }

    // Three of "HH" at 36pt take 253pt, more than a fifth less than the 270 there is: the gaps give way
    [Test]
    public async Task ARowThatNearlyFillsTheChart_HasItsGapsTightened() =>
        await KeysAre(ChartDrawing.Of(Chart(["HH", "HH", "HH"], ChartLegendPosition.Bottom, 36), 300, 300), "29.83,269.2 118.43,269.2 207.03,269.2");

    [Test]
    [Arguments("HH HH HH HH", 36, 300, "76.23,221.2 160.64,221.2 76.23,270.7 160.64,270.7")]
    [Arguments("HH HH HH HH HH HH HH", 36, 300, "34.02,171.7 118.43,171.7 202.84,171.7 34.02,221.2 118.43,221.2 202.84,221.2 34.02,270.7")]
    // Every entry is as wide as the widest
    [Arguments(mixed, 24, 400, "61.34,208 207.34,208 61.34,243 207.34,243 61.34,278 207.34,278")]
    public async Task ARowTooWide_IsSetInRows(string names, double size, int width, string keys) =>
        await KeysAre(ChartDrawing.Of(Chart(names.Split(' '), ChartLegendPosition.Bottom, size), width, 300), keys);

    [Test]
    public async Task TheRowsAreTakenOffThePlot()
    {
        var plot = ChartDrawing.Of(Chart(["HH", "HH", "HH", "HH"], ChartLegendPosition.Bottom, 36), 300, 300).Filled(plotColor).Single();

        await Assert.That(plot.Y).IsEqualTo(11);
        await Assert.That(plot.Y + plot.Height).IsEqualTo(185.5f).Within(0.3f);
    }

    // The place of the first row left out is kept: two rows are drawn of the four, and three taken
    [Test]
    [Arguments(90, 1, 38)]
    [Arguments(130, 2, 11)]
    [Arguments(286, 4, 95.4)]
    [Arguments(290, 5, 64.4)]
    public async Task RowsThereIsNoRoomFor_AreLeftOut(int height, int rows, double bottom)
    {
        var drawing = ChartDrawing.Of(Chart(Enumerable.Repeat("HHHHHHHH", 7), ChartLegendPosition.Bottom, 24), 264, height);
        var plot = drawing.Filled(plotColor);

        await Assert.That(Keys(drawing).Count).IsEqualTo(rows);
        await Assert.That(plot.Count == 0 ? 11 : plot[0].Y + plot[0].Height).IsEqualTo((float) bottom).Within(0.5f);
    }

    [Test]
    [Arguments(nameof(ChartLegendPosition.Bottom), 500, "38.45,214 38.45,278", 2)]
    [Arguments(nameof(ChartLegendPosition.Right), 500, "335.83,45.5 335.83,254.5", 7)]
    [Arguments(nameof(ChartLegendPosition.Right), 800, "552.99,45.5 552.99,167.5", 4)]
    public async Task ANameTooLong_IsWrapped(string position, int width, string keys, int lines)
    {
        var drawing = ChartDrawing.Of(Chart([words, "HH"], At(position), 24), width, 300);
        var label = drawing.Label(words);

        await KeysAre(drawing, keys);
        await Assert.That(label.Height).IsEqualTo(lines * 29.297f).Within(0.1f);
    }

    // "HHHHHHHHHHH" at 12pt is 82.2pt wide. A third of the chart, less a point and a half and two keys, is
    // 82 at 290pt and 82.7 at 292
    [Test]
    [Arguments(290, 2)]
    [Arguments(292, 1)]
    public async Task ASideLegend_WrapsInAThirdOfTheChart(int width, int lines)
    {
        var drawing = ChartDrawing.Of(Chart(["HHHHHHHHHHH", "H"], ChartLegendPosition.Right, 12), width, 200);

        await Assert.That(drawing.Label("HHHHHHHHHHH").Height).IsEqualTo(lines * 14.648f).Within(0.1f);
    }

    [Test]
    [Arguments(nameof(ChartLegendPosition.Right), words, "Alpha bravo charlie delta echo foxtrot golf hotel india…")]
    [Arguments(nameof(ChartLegendPosition.Right), "HHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHH", "HHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHHH…")]
    public async Task ANameOfTooManyLines_EndsInAnEllipsis(string position, string name, string shown)
    {
        var drawing = ChartDrawing.Of(Chart([name, "HH"], At(position), 24), 300, 300);

        // It leaves no room for the entry after it
        await Assert.That(drawing.Texts.Single()).IsEqualTo(shown);
        await Assert.That(Keys(drawing).Single().Y).IsEqualTo(34).Within(0.3f);
    }

    [Test]
    [Arguments(24, 5, 340.57, 30, 35.03)]
    [Arguments(12, 8, 365.41, 28.2, 20.52)]
    public async Task AColumnTooTall_IsCutShort(double size, int shown, double left, double first, double pitch)
    {
        var keys = Keys(ChartDrawing.Of(Chart(Enumerable.Repeat("HH", 20), ChartLegendPosition.Right, size), 400, 200));

        await Assert.That(keys.Count).IsEqualTo(shown);
        await Assert.That(keys[0].X).IsEqualTo((float) left).Within(0.3f);
        await Assert.That(keys[0].Y).IsEqualTo((float) first).Within(0.3f);
        await Assert.That(keys[1].Y - keys[0].Y).IsEqualTo((float) pitch).Within(0.05f);
    }

    // Beside the plot in the corner, and over it as well where it is no more than a third of the height
    [Test]
    [Arguments(300, 16.3, 72.6, 283)]
    [Arguments(190, 22.3, 17, 179)]
    public async Task InTheCorner(int height, double key, double top, double bottom)
    {
        var chart = Chart(["HH", "HH", "HH"], ChartLegendPosition.TopRight, 12);
        var drawing = ChartDrawing.Of(chart, 400, height);
        var plot = drawing.Filled(plotColor).Single();
        var beside = ChartDrawing.Of(
            chart with
            {
                Legend = chart.Legend! with
                {
                    Position = ChartLegendPosition.Right
                }
            },
            400,
            height).Filled(plotColor).Single();

        await Assert.That(Keys(drawing)[0].Y).IsEqualTo((float) key).Within(0.1f);
        await Assert.That(plot.Y).IsEqualTo((float) top).Within(0.3f);
        await Assert.That(plot.Y + plot.Height).IsEqualTo((float) bottom).Within(0.3f);
        await Assert.That((plot.X, plot.Width)).IsEqualTo((beside.X, beside.Width));
    }

    // Its rows and columns share the box the file gives it
    [Test]
    [Arguments(nameof(ChartLegendPosition.Right), "HH HH HH HH HH HH", 0.5, 0.5, "29.25,105 61.84,105 94.43,105 127.02,105 159.61,105 192.21,105")]
    [Arguments(nameof(ChartLegendPosition.Bottom), "HH HH HH HH HH HH", 0.9, 0.1, "52.11,45 107.56,45 163,45 218.45,45 273.9,45 329.35,45")]
    [Arguments(nameof(ChartLegendPosition.Right), mixed, 0.5, 0.5, "36.8,55 136.8,55 36.8,105 136.8,105 36.8,155 136.8,155")]
    public async Task InABoxOfItsOwn(string position, string names, double width, double height, string keys)
    {
        var chart = Chart(names.Split(' '), At(position), 12) with
        {
            Legend = new(At(position), new(0.05, 0.1, width, height), Text(12))
            {
                Sized = true
            }
        };

        await KeysAre(ChartDrawing.Of(chart, 400, 300), keys);
    }

    [Test]
    [Arguments(nameof(ChartLegendPosition.Right), "25.55,40.3 25.55,60.8 25.55,81.3")]
    [Arguments(nameof(ChartLegendPosition.Bottom), "28.87,40.3 61.83,40.3 94.79,40.3 127.74,40.3 160.7,40.3 193.66,40.3")]
    public async Task DraggedFromItsPlace_KeepsItsSize(string position, string keys)
    {
        var count = keys.Split(' ').Length;
        var chart = Chart(Enumerable.Repeat("HH", count), At(position), 12) with
        {
            Legend = new(At(position), new(0.05, 0.1, 0.95, 0.9), Text(12))
        };

        await KeysAre(ChartDrawing.Of(chart, 400, 300), keys);
    }

    // A marker is no larger there than three fifths of the text, in whole points, and as it is in the plot where that is
    // smaller: PowerPoint 16 (2026-12-27), at 36 sizes of text
    [Test]
    [Arguments(6, 20, 3)]
    [Arguments(6.7, 20, 3)]
    [Arguments(10, 20, 6)]
    [Arguments(11.7, 20, 6)]
    [Arguments(12, 20, 7)]
    [Arguments(12, 72, 7)]
    [Arguments(12, 7, 7)]
    [Arguments(12, 5, 5)]
    [Arguments(23, 20, 13)]
    [Arguments(24, 20, 14)]
    [Arguments(26.7, 20, 15)]
    [Arguments(48, 72, 28)]
    [Arguments(48, 20, 20)]
    public async Task AMarker_IsNoLargerThanItsText(double text, int marker, double expected)
    {
        var look = $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{(int) Math.Round(text * 100)}\"/></a:pPr></a:p></c:txPr>";
        var space = ChartXml.Space(
            ChartXml.Lines(ChartXml.LineSeries(0, "1 2", ChartXml.Marker("square", marker, seriesColor))),
            chart: $"<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/>{look}</c:legend>",
            automaticLayout: true);
        var markers = ChartXml.Draw(space).Filled(seriesColor).OrderBy(_ => _.X).ToList();

        // Those of the two points, and then the legend's
        await Assert.That((double) markers[0].Width).IsEqualTo(marker).Within(0.01);
        await Assert.That((double) markers[^1].Width).IsEqualTo(expected).Within(0.01);
    }

    [Test]
    [Arguments("<c:legendPos val=\"tr\"/>", nameof(ChartLegendPosition.TopRight), false)]
    [Arguments("<c:legendPos val=\"b\"/><c:layout><c:manualLayout><c:x val=\"0.1\"/><c:y val=\"0.1\"/></c:manualLayout></c:layout>", nameof(ChartLegendPosition.Bottom), false)]
    [Arguments("<c:legendPos val=\"r\"/><c:layout><c:manualLayout><c:x val=\"0.1\"/><c:y val=\"0.1\"/><c:w val=\"0.5\"/><c:h val=\"0.5\"/></c:manualLayout></c:layout>", nameof(ChartLegendPosition.Right), true)]
    public async Task WhatTheFileSays(string legend, string position, bool sized)
    {
        var read = ChartXml.Read(ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2")), chart: $"<c:legend>{legend}</c:legend>")).Legend!;

        await Assert.That(read.Position).IsEqualTo(At(position));
        await Assert.That(read.Sized).IsEqualTo(sized);
    }
}
