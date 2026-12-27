using static ChartXml;
using TUnit.Assertions.Enums;

/// <summary>
/// What a chart draws where a cell was blank, or held <c>#N/A</c>, as PowerPoint 16 draws it:
/// <c>c:dispBlanksAs</c> leaves a gap, plots nothing at all, or joins the points either side, and a chart
/// without one plots nothing, which is the schema's default and not the gap it looks like. A line runs
/// straight past <c>#N/A</c> whatever the setting, unless the chart asks for it to be shown as a blank cell.
/// </summary>
public class ChartBlankTests
{
    const string marker = "<c:marker><c:symbol val=\"square\"/><c:size val=\"6\"/><c:spPr><a:solidFill><a:srgbClr val=\"ABCDEF\"/></a:solidFill></c:spPr></c:marker>";

    const string labels = "<c:dLbls><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/></c:dLbls>";

    const string notAvailableAsBlank = "<c:extLst><c:ext uri=\"{56B9EC1D-385E-4148-901F-78D8002777C0}\" xmlns:c16r3=\"http://schemas.microsoft.com/office/drawing/2017/03/chart\"><c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val=\"1\"/></c16r3:dataDisplayOptions16></c:ext></c:extLst>";

    static string Blanks(string? setting) => setting == null ? "" : $"<c:dispBlanksAs val=\"{setting}\"/>";

    // A place on a chart of so many categories: the points stand mid-category, and a unit is 100pt
    static string At((float X, float Y) point, int categories) =>
        FormattableString.Invariant($"{(point.X - 50) / (400f / categories) - 0.5f:0.##},{(450 - point.Y) / 100:0.##}");

    // The joined points, as category,value: "0,1 1,2 | 3,1" is a line with a gap in it
    static string Path(ChartDrawing drawing, int categories)
    {
        var path = new StringBuilder();
        (float X, float Y)? last = null;
        foreach (var (from, to) in drawing.Strokes(Colors[0]))
        {
            if (last == null || Math.Abs(last.Value.X - from.X) > 0.1 || Math.Abs(last.Value.Y - from.Y) > 0.1)
            {
                path.Append(last == null ? "" : " | ").Append(At(from, categories));
            }

            path.Append(' ').Append(At(to, categories));
            last = to;
        }

        return path.ToString();
    }

    static string Markers(ChartDrawing drawing, int categories) =>
        string.Join(' ', drawing.Filled("ABCDEF").Select(_ => At((_.X + _.Width / 2, _.Y + _.Height / 2), categories)));

    [Test]
    [Arguments(null, "1 2 - 1 3", "0,1 1,2 2,0 3,1 4,3", "0,1 1,2 2,0 3,1 4,3", "1 2 0 1 3")]
    [Arguments("zero", "1 2 - 1 3", "0,1 1,2 2,0 3,1 4,3", "0,1 1,2 2,0 3,1 4,3", "1 2 0 1 3")]
    [Arguments("gap", "1 2 - 1 3", "0,1 1,2 | 3,1 4,3", "0,1 1,2 3,1 4,3", "1 2 1 3")]
    [Arguments("span", "1 2 - 1 3", "0,1 1,2 3,1 4,3", "0,1 1,2 3,1 4,3", "1 2 1 3")]
    [Arguments("zero", "- 2 1 -", "0,0 1,2 2,1 3,0", "0,0 1,2 2,1 3,0", "0 2 1 0")]
    [Arguments("span", "- 2 - - 1 -", "1,2 4,1", "1,2 4,1", "2 1")]
    [Arguments(null, "1 2 #N/A 1 3", "0,1 1,2 3,1 4,3", "0,1 1,2 3,1 4,3", "1 2 1 3")]
    [Arguments("zero", "1 2 #N/A 1 3", "0,1 1,2 3,1 4,3", "0,1 1,2 3,1 4,3", "1 2 1 3")]
    [Arguments("gap", "1 2 #N/A 1 3", "0,1 1,2 3,1 4,3", "0,1 1,2 3,1 4,3", "1 2 1 3")]
    [Arguments("gap", "#N/A 2 1 #N/A", "1,2 2,1", "1,2 2,1", "2 1")]
    public async Task ALine(string? setting, string points, string path, string markers, string texts)
    {
        var drawing = Draw(Space(Lines(LineSeries(0, points, marker + labels)), chart: Blanks(setting)));
        var categories = points.Split(' ').Length;

        await Assert.That(Path(drawing, categories)).IsEqualTo(path);
        await Assert.That(Markers(drawing, categories)).IsEqualTo(markers);
        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo(texts);
    }

    [Test]
    [Arguments("gap", "0,1 1,2 | 3,1 4,3")]
    [Arguments("zero", "0,1 1,2 2,0 3,1 4,3")]
    [Arguments("span", "0,1 1,2 3,1 4,3")]
    public async Task NotAvailable_IsABlankWhereTheChartSaysSo(string setting, string path)
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "1 2 #N/A 1 3")), chart: Blanks(setting) + notAvailableAsBlank));

        await Assert.That(Path(drawing, 5)).IsEqualTo(path);
    }

    // Stacked, a blank adds nothing to the lines over it whatever the setting
    [Test]
    [Arguments("gap")]
    [Arguments("span")]
    [Arguments("zero")]
    public async Task AStackedLine_TakesABlankAsNothing(string setting)
    {
        var drawing = Draw(Space(Lines(LineSeries(0, "1 - 1") + LineSeries(1, "2 1 2"), "stacked"), chart: Blanks(setting)));

        await Assert.That(Path(drawing, 3)).IsEqualTo("0,1 1,0 2,1");
        await Assert.That(drawing.Strokes(Colors[1]).Select(_ => MathF.Round(_.To.Y))).IsEquivalentTo([350f, 150f], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(null, "1 2 - 1 3", 1)]
    [Arguments("zero", "1 2 - 1 3", 1)]
    [Arguments("span", "1 2 - 1 3", 1)]
    [Arguments("gap", "1 2 - 1 3", 2)]
    [Arguments("gap", "1 2 #N/A 1 3", 2)]
    [Arguments("zero", "1 2 #N/A 1 3", 1)]
    public async Task AnArea(string? setting, string points, int pieces)
    {
        var drawing = Draw(Space(Areas(Series(0, points)), chart: Blanks(setting)));
        var areas = drawing.Filled(Colors[0]);

        await Assert.That(areas.Count).IsEqualTo(pieces);

        // A gap falls straight down from the points at its edges, and nothing reaches the blank's place
        if (pieces == 2)
        {
            await Assert.That(areas[0].X + areas[0].Width).IsEqualTo(170f).Within(0.01f);
            await Assert.That(areas[1].X).IsEqualTo(330f).Within(0.01f);
            await Assert.That(ChartDrawing.Outline(areas[0]).Count(_ => Math.Abs(_.X - 170) < 0.01)).IsEqualTo(2);
        }
        else
        {
            await Assert.That(ChartDrawing.Outline(areas[0]).Where(_ => Math.Abs(_.X - 250) < 0.01).All(_ => Math.Abs(_.Y - 450) < 0.01)).IsTrue();
        }
    }

    [Test]
    [Arguments(null, "0,1 1,2 2,0 3,1")]
    [Arguments("zero", "0,1 1,2 2,0 3,1")]
    [Arguments("gap", "0,1 1,2 | 3,1 3,1")]
    [Arguments("span", "0,1 1,2 3,1")]
    public async Task AScatter(string? setting, string path)
    {
        // x runs 0 to 4, so a point at x stands where the fourth of five categories' x + 0.5 does
        var points = path.Contains('|') ? "1,1 2,2 3,- 4,1 4,1" : "1,1 2,2 3,- 4,1";
        var drawing = Draw(Space(Scatter(ScatterSeries(0, points)), ValueAxis("<c:max val=\"4.5\"/><c:min val=\"0.5\"/>", id: "1", position: "b") + ValueAxis(), Blanks(setting)));

        await Assert.That(Path(drawing, 4)).IsEqualTo(path);
    }

    [Test]
    public async Task AScatter_RunsPastNotAvailable()
    {
        var drawing = Draw(Space(Scatter(ScatterSeries(0, "1,1 2,2 3,#N/A 4,1")), ValueAxis("<c:max val=\"4.5\"/><c:min val=\"0.5\"/>", id: "1", position: "b") + ValueAxis(), Blanks("gap")));

        await Assert.That(Path(drawing, 4)).IsEqualTo("0,1 1,2 3,1");
    }

    // Round a radar of four spokes, 0, 90, 180 and 270 degrees from twelve, its circle about 250, 250
    [Test]
    [Arguments("zero", 4, true)]
    [Arguments("gap", 2, false)]
    [Arguments("span", 3, false)]
    public async Task ARadar(string setting, int sides, bool centred)
    {
        var plot = $"<c:radarChart><c:radarStyle val=\"standard\"/><c:varyColors val=\"0\"/>{LineSeries(0, "2 - 2 2")}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>";
        var strokes = Draw(Space(plot, chart: Blanks(setting))).Strokes(Colors[0]);

        await Assert.That(strokes.Count).IsEqualTo(sides);
        await Assert.That(strokes.Any(_ => Math.Abs(_.To.X - 250) < 0.1 && Math.Abs(_.To.Y - 250) < 0.1)).IsEqualTo(centred);
    }

    [Test]
    [Arguments("gap", "1 - 3", "1 3")]
    [Arguments("zero", "1 - 3", "1 0 3")]
    [Arguments(null, "1 - 3", "1 0 3")]
    [Arguments("gap", "1 #N/A 3", "1 #N/A 3")]
    public async Task AColumnsLabel(string? setting, string points, string texts)
    {
        var drawing = Draw(Space(Bars(Series(0, points, labels)), chart: Blanks(setting)));

        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo(texts);
    }

    // Each stretch shows its top and its front, and the ribbon one of its ends
    [Test]
    [Arguments("gap", 1)]
    [Arguments("span", 2)]
    [Arguments("zero", 3)]
    public async Task ARibbon(string setting, int stretches)
    {
        var plot = Lines(Series(0, "1 2 - 3")).Replace("lineChart", "line3DChart");
        var drawing = Draw(Space(plot, chart: Blanks(setting), view: ChartDepthXml.AtRightAngles));

        await Assert.That(drawing.Shapes.Count).IsEqualTo(2 * stretches + 1);
    }
}
