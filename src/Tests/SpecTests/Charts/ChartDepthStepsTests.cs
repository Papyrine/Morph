using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// How many steps the value axis of a 3-D chart takes. The numbers are those PowerPoint 16 exported (2026-12-27) for the
/// same charts at the two sizes between which it takes another step, or two where it takes none between them.
/// </summary>
public class ChartDepthStepsTests
{
    const string plain = "15 20 30 0 - -";

    static string Look(int size) =>
        $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size * 100}\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:pPr></a:p></c:txPr>";

    static string Axis(string element, int id, int size) =>
        $"<c:{element}><c:axId val=\"{id}\"/><c:scaling/><c:delete val=\"0\"/>{Look(size)}<c:crossAx val=\"{(id == 2 ? 1 : 2)}\"/></c:{element}>";

    // Two series of so many categories, whose values are the greatest or two fifths of it
    static ChartDrawing Chart(string kind, double most, string view, float width, float height, int size, int names, int categories, bool layout, string target, string legend)
    {
        var rows = Enumerable.Range(0, 2).Select(row => string.Join(' ', Enumerable.Range(0, categories).Select(_ => (row + _) % 3 == 0 ? most : most * 0.4))).ToList();
        var axes = Axis("catAx", 1, names) + Axis("valAx", 2, size) + (kind.Contains("clustered") ? "" : Axis("serAx", 3, names));
        var space = Space(Plot(kind, rows), axes, legend, View(view), !layout).Replace("<c:layoutTarget val=\"inner\"/>", $"<c:layoutTarget val=\"{target}\"/>");
        return Draw(space, width, height);
    }

    static string Numbers(ChartDrawing drawing) =>
        string.Join(' ', drawing.Texts.Where(_ => double.TryParse(_, CultureInfo.InvariantCulture, out var _)));

    static string Up(string kind, double most, string view, float width, float height, int size = 12, int names = 12, int categories = 3, bool layout = false, string target = "inner", string legend = "") =>
        Numbers(Chart(kind, most, view, width, height, size, names, categories, layout, target, legend));

    [Test]
    [Arguments("area", 6, 300, 12, 231, "0 2 4 6", 234, "0 1 2 3 4 5 6")]
    [Arguments("area", 10, 300, 12, 201, "0 5 10", 204, "0 2 4 6 8 10")]
    [Arguments("clustered bar", 10, 300, 12, 159, "0 5 10", 162, "0 2 4 6 8 10")]
    [Arguments("clustered bar", 10, 300, 12, 237, "0 2 4 6 8 10", 240, "0 1 2 3 4 5 6 7 8 9 10")]
    [Arguments("area", 5, 300, 24, 288, "0 5", 292, "0 2 4 6")]
    [Arguments("area", 5, 300, 24, 404, "0 2 4 6", 408, "0 1 2 3 4 5")]
    [Arguments("line", 8, 400, 12, 282, "0 2 4 6 8", 288, "0 1 2 3 4 5 6 7 8")]
    // The width counts for as much as it does to how large the chart is drawn
    [Arguments("area", 6, 600, 12, 156, "0 10", 162, "0 5 10")]
    [Arguments("clustered bar", 8, 200, 12, 192, "0 2 4 6 8", 198, "0 1 2 3 4 5 6 7 8")]
    public async Task ByItsHeight(string kind, int most, int width, int size, int lower, string fewer, int higher, string more)
    {
        await Assert.That(Up(kind, most, plain, width, lower, size)).IsEqualTo(fewer);
        await Assert.That(Up(kind, most, plain, width, higher, size)).IsEqualTo(more);
    }

    [Test]
    [Arguments("area", 6, "15 60 30 0 - -", 252, 258)]
    [Arguments("area", 6, "15 20 100 0 - -", 246, 252)]
    [Arguments("clustered bar", 8, "0 20 30 0 - -", 198, 204)]
    [Arguments("clustered bar", 8, "-20 20 30 0 - -", 228, 234)]
    [Arguments("clustered bar", 8, "15 20 30 0 150 -", 186, 192)]
    [Arguments("area", 6, "30 20 30 1 - -", 240, 246)]
    public async Task ByItsView(string kind, int most, string view, int lower, int higher)
    {
        await Assert.That(Up(kind, most, view, 400, lower).Split(' ').Length).IsEqualTo(most / 2 + 1);
        await Assert.That(Up(kind, most, view, 400, higher).Split(' ').Length).IsEqualTo(most + 1);
    }

    // The size of the names under it is not counted, though it makes the axis shorter
    [Test]
    [Arguments(6)]
    [Arguments(30)]
    public async Task WhateverItsNamesTake(int names)
    {
        await Assert.That(Up("area", 6, plain, 400, 222, names: names)).IsEqualTo("0 2 4 6");
        await Assert.That(Up("area", 6, plain, 400, 228, names: names)).IsEqualTo("0 1 2 3 4 5 6");
    }

    // That of a legend is
    [Test]
    public async Task OutsideALegend()
    {
        var legend = $"<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/>{Look(12)}</c:legend>";
        await Assert.That(Up("area", 6, plain, 400, 252, legend: legend)).IsEqualTo("0 2 4 6");
        await Assert.That(Up("area", 6, plain, 400, 258, legend: legend)).IsEqualTo("0 1 2 3 4 5 6");
    }

    // In a layout of the plot's own it goes by that box, whether it is that of the axes or that with the labels
    [Test]
    [Arguments("clustered bar", 8, "inner", 234, 240)]
    [Arguments("clustered bar", 8, "outer", 234, 240)]
    [Arguments("area", 6, "inner", 264, 270)]
    [Arguments("area", 6, "outer", 264, 270)]
    public async Task InALayout(string kind, int most, string target, int lower, int higher)
    {
        await Assert.That(Up(kind, most, plain, 400, lower, layout: true, target: target).Split(' ').Length).IsEqualTo(most / 2 + 1);
        await Assert.That(Up(kind, most, plain, 400, higher, layout: true, target: target).Split(' ').Length).IsEqualTo(most + 1);
    }

    // However low it is, a surface has room for four steps, where an area is left with one or two
    [Test]
    [Arguments("surface", 8, 174, "0 2 4 6 8")]
    [Arguments("area", 8, 174, "0 5 10")]
    [Arguments("surface", 3, 80, "0 1 2 3")]
    [Arguments("surface", 8, 80, "0 2 4 6 8")]
    [Arguments("surface", 9, 80, "0 5 10")]
    [Arguments("surface", 10, 188, "0 5 10")]
    [Arguments("surface", 12, 80, "0 5 10 15")]
    [Arguments("surface", 100, 80, "0 50 100")]
    [Arguments("surface", 6, 231, "0 2 4 6")]
    [Arguments("surface", 6, 234, "0 1 2 3 4 5 6")]
    public async Task ASurface_TakesFourAtLeast(string kind, int most, int height, string expected) =>
        await Assert.That(Up(kind, most, plain, 300, height)).IsEqualTo(expected);

    // Seen from straight above its axis has no height, and it takes five at every size
    [Test]
    [Arguments(5, 420, "4-5 3-4 2-3 1-2 0-1")]
    [Arguments(5, 190, "4-5 3-4 2-3 1-2 0-1")]
    [Arguments(7, 300, "6-8 4-6 2-4 0-2")]
    [Arguments(9, 300, "8-10 6-8 4-6 2-4 0-2")]
    [Arguments(40, 300, "30-40 20-30 10-20 0-10")]
    public async Task FromAbove_ItTakesFive(int most, int height, string bands) =>
        await Assert.That(string.Join(' ', Bands(Chart("contour", most, "90 0 0 0 - -", 300, height, 10, 10, 3, false, "inner", Listed("r", 10))))).IsEqualTo(bands);

    static string Listed(string position, int size) =>
        $"<c:legend><c:legendPos val=\"{position}\"/><c:overlay val=\"0\"/>{Look(size)}</c:legend>";

    static IEnumerable<string> Bands(ChartDrawing drawing) =>
        drawing.Texts.Where(_ => _.Contains('-'));

    // Across a chart they go by how long the axis is
    [Test]
    [Arguments(8, 12, false, "", 232, "0 5 10", 244, "0 2 4 6 8")]
    [Arguments(8, 12, false, "", 508, "0 2 4 6 8", 520, "0 1 2 3 4 5 6 7 8")]
    [Arguments(100, 12, false, "", 304, "0 50 100", 316, "0 20 40 60 80 100")]
    [Arguments(8, 24, false, "", 232, "0 10", 244, "0 5 10")]
    [Arguments(8, 12, true, "", 280, "0 5 10", 292, "0 2 4 6 8")]
    [Arguments(8, 12, false, "r", 280, "0 5 10", 292, "0 2 4 6 8")]
    public async Task Across(int most, int size, bool layout, string legend, int narrower, string fewer, int wider, string more)
    {
        var listed = legend == "" ? "" : Listed(legend, 12);
        await Assert.That(Up("across clustered bar", most, plain, narrower, 260, size, layout: layout, legend: listed)).IsEqualTo(fewer);
        await Assert.That(Up("across clustered bar", most, plain, wider, 260, size, layout: layout, legend: listed)).IsEqualTo(more);
    }

    static ChartDrawing Banded(string legend, int height)
    {
        var axes = Axis("catAx", 1, 12) + Axis("valAx", 2, 12) + Axis("serAx", 3, 12);
        return Draw(Space(Plot("surface", ["5 2 0", "0 1.5 5", "2.5 5 1"]), axes, legend, View("20 20 30 0 - -"), true), 300, height);
    }

    // The legend under the chart is made for the bands there would be beside the narrowest one, and what is listed starts
    // at the corner of that: five bands in one row, but where it was made for ten in two
    [Test]
    [Arguments(296, 82.2, 283.5)]
    [Arguments(301, 82.2, 288.5)]
    [Arguments(306, 73.9, 274.5)]
    [Arguments(316, 73.9, 284.5)]
    public async Task ItsBands_StartWhereTheLegendWasMade(int height, double left, double baseline)
    {
        var first = Banded(Listed("b", 12), height).Label("0-1");

        // The foot of 12pt letters is 3pt or so under their middle
        await Assert.That((double) first.X).IsEqualTo(left).Within(1);
        await Assert.That((double) first.CentreY).IsEqualTo(baseline - 3.4).Within(1);
    }

    // An entry taken out is the first or the second as they are listed: from the top beside the chart, and from the
    // lowest band under it
    [Test]
    [Arguments("r", 0, "3-4 2-3 1-2 0-1")]
    [Arguments("r", 1, "4-5 2-3 1-2 0-1")]
    [Arguments("b", 0, "1-2 2-3 3-4 4-5")]
    [Arguments("b", 1, "0-1 2-3 3-4 4-5")]
    public async Task ABandTakenOutOfTheLegend(string position, int index, string expected)
    {
        var legend = Listed(position, 12).Replace("<c:overlay", $"<c:legendEntry><c:idx val=\"{index}\"/><c:delete val=\"1\"/></c:legendEntry><c:overlay");
        await Assert.That(string.Join(' ', Bands(Banded(legend, 260)))).IsEqualTo(expected);
    }

    // Its bands are a step apart, so its axis is an ordinary one even where the file has a logarithmic one
    [Test]
    public async Task ASurface_HasNoLogarithmicAxis()
    {
        var axes = Axis("catAx", 1, 12) + Axis("valAx", 2, 12).Replace("<c:scaling/>", "<c:scaling><c:logBase val=\"10\"/></c:scaling>") + Axis("serAx", 3, 12);
        var drawing = Draw(Space(Plot("surface", ["5 2 0", "0 1.5 5", "2.5 5 1"]), axes, Listed("r", 12), View("20 20 30 0 - -"), true), 300, 260);

        await Assert.That(Numbers(drawing)).IsEqualTo("0 1 2 3 4 5");
        await Assert.That(string.Join(' ', Bands(drawing))).IsEqualTo("4-5 3-4 2-3 1-2 0-1");
    }

    // A surface's legend lists its bands, and there are as many as its axis takes beside a legend of the bands it takes
    // beside the narrowest one. Each is where it is read for: a legend at its right, its left, over and under it.
    [Test]
    [Arguments("r", 9, 271, 5, 276, 10)]
    [Arguments("r", 12, 266, 5, 271, 10)]
    [Arguments("l", 9, 271, 5, 276, 10)]
    [Arguments("l", 12, 266, 5, 271, 10)]
    [Arguments("b", 12, 256, 5, 316, 5)]
    [Arguments("t", 12, 256, 5, 316, 5)]
    public async Task BesideALegendOfItsBands(string position, int size, int lower, int fewer, int higher, int more)
    {
        foreach (var (height, count) in new[] {(lower, fewer), (higher, more)})
        {
            var drawing = Banded(Listed(position, size), height);
            await Assert.That(Bands(drawing).Count()).IsEqualTo(count);
            await Assert.That(Numbers(drawing).Split(' ').Length).IsEqualTo(count + 1);
        }
    }
}
