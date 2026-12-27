using static ChartXml;

/// <summary>
/// How large a radar chart's web is, how many steps it has and where its names stand. The numbers are read off what
/// PowerPoint 16 exported of the same charts (2026-12-27), five spokes with names and numbers in Calibri.
/// </summary>
public class ChartRadarTests
{
    static string Text(int size) =>
        $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size * 100}\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:pPr></a:p></c:txPr>";

    // Names of no size are not shown, and a target is a layout of eight tenths of the chart
    static ChartDrawing Radar(float width, float height, int names, int numbers, string target = "", string values = "3 1 2 4 2", string? categories = null)
    {
        var series = LineSeries(0, values, categories: categories ?? Categories(Enumerable.Range(1, values.Split(' ').Length).Select(_ => $"C{_}")));
        var space = Space(
            $"<c:radarChart><c:radarStyle val=\"marker\"/><c:varyColors val=\"0\"/>{series}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>",
            CategoryAxis(labels: names > 0, extra: Text(Math.Max(names, 12))) + ValueAxis("", Text(numbers), true),
            automaticLayout: target == "");
        return Draw(space.Replace("<c:layoutTarget val=\"inner\"/>", $"<c:layoutTarget val=\"{target}\"/>"), width, height);
    }

    static List<ChartLabel> Numbers(ChartDrawing drawing) =>
        [.. drawing.Labels.Where(_ => !_.Text.StartsWith('C'))];

    static float Radius(ChartDrawing drawing)
    {
        var numbers = Numbers(drawing);
        return numbers.Max(_ => _.Y) - numbers.Min(_ => _.Y);
    }

    static async Task Is(ChartDrawing drawing, string ticks, double radius)
    {
        await Assert.That(string.Join(' ', Numbers(drawing).Select(_ => _.Text))).IsEqualTo(ticks);
        await Assert.That((double) Radius(drawing)).IsEqualTo(radius).Within(0.35);
    }

    const string two = "0 2 4";
    const string four = "0 1 2 3 4";
    const string eight = "0 0.5 1 1.5 2 2.5 3 3.5 4";

    // The steps go by half of the chart's shorter side, less 5pt, and not by what the names leave of it
    [Test]
    [Arguments(600, 140, 12, 12, two, 45.9)]
    [Arguments(600, 145, 12, 12, four, 48.4)]
    [Arguments(600, 270, 12, 12, four, 110.9)]
    [Arguments(600, 275, 12, 12, eight, 113.4)]
    [Arguments(140, 440, 12, 12, two, 45.9)]
    [Arguments(145, 440, 12, 12, four, 48.4)]
    [Arguments(275, 440, 12, 12, eight, 113.5)]
    [Arguments(600, 275, 24, 12, eight, 94.9)]
    [Arguments(600, 275, 12, 24, four, 113.4)]
    [Arguments(600, 272, 24, 24, four, 93.4)]
    // With no names it is as large as the highest number leaves room for, or the margins at its sides
    [Arguments(600, 140, 0, 12, two, 57.7)]
    [Arguments(600, 145, 0, 12, four, 60.2)]
    [Arguments(600, 145, 0, 24, two, 52.9)]
    [Arguments(100, 440, 0, 12, two, 39)]
    [Arguments(275, 440, 0, 12, eight, 126.6)]
    // In a low chart it keeps a part of the room from its names
    [Arguments(600, 80, 12, 12, two, 16.6)]
    [Arguments(600, 120, 24, 24, "0 5", 26.5)]
    [Arguments(600, 100, 24, 12, two, 17.8)]
    public async Task ItsSizeAndSteps(int width, int height, int names, int numbers, string ticks, double radius) =>
        await Is(Radar(width, height, names, numbers), ticks, radius);

    // An inner layout is the web's own, and any other has its names in it as well
    [Test]
    [Arguments("inner", 330, 24, four, 132.1)]
    [Arguments("inner", 325, 24, two, 130)]
    [Arguments("inner", 330, 0, four, 132.1)]
    [Arguments("outer", 330, 24, four, 94.4)]
    [Arguments("outer", 330, 0, four, 117.5)]
    [Arguments("outer", 100, 24, "0 5", 19)]
    public async Task InALayout(string target, int height, int names, string ticks, double radius) =>
        await Is(Radar(600, height, names, 24, target), ticks, radius);

    // Names that are all empty are as none
    [Test]
    public async Task EmptyNames_TakeNoRoom() =>
        await Is(Radar(600, 145, 12, 12, categories: Categories(["", "", "", "", ""])), four, 60.2);

    // They stand 1.04 of the radius out, and the top one a tenth of its size over that
    [Test]
    [Arguments(12, 160)]
    [Arguments(12, 440)]
    [Arguments(24, 160)]
    [Arguments(24, 440)]
    public async Task WhereItsNamesStand(int size, int height)
    {
        var drawing = Radar(600, height, size, size, values: "3 1 2 4");
        var reach = Radius(drawing) * 1.04;
        var (top, right, foot, left) = (drawing.Label("C1"), drawing.Label("C2"), drawing.Label("C3"), drawing.Label("C4"));

        await Assert.That((double) (top.Y + top.Height)).IsEqualTo(height / 2d - reach - 0.09 * size).Within(0.1);
        await Assert.That((double) right.X).IsEqualTo(300 + reach).Within(0.1);
        await Assert.That((double) foot.Y).IsEqualTo(height / 2d + reach).Within(0.1);
        await Assert.That((double) (left.X + left.Width)).IsEqualTo(300 - reach).Within(0.1);
    }
}
