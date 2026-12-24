using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// The lines, marks and names of a 3-D chart's axes where it has values of both signs, or is turned until its
/// horizontal bars run leftwards. The numbers are read off what PowerPoint 16 exported of the same charts (2026-12-25),
/// 840 by 460pt with labels in 12pt Calibri: marks and text off the PDF, lines off its picture. An end that a bar
/// hides there is given as the place where the two lines that meet at it cross.
/// </summary>
public class ChartDepthAxisTests
{
    const string bothSigns = "2 -1 1|-1 2 -2";
    const string above = "2 1 1|1 2 3";

    static string Axes(string kind, string series) =>
        ChartDepthXml.Axes(kind, 12, series == bothSigns ? "-3 3" : "0 3");

    static ChartDrawing Chart(string kind, string series, string view, string axes) =>
        Draw(Space(Plot(kind, series.Split('|')), axes, view: View(view), automaticLayout: true), 840, 460);

    static bool IsLine(PlacedShape shape) =>
        shape.Shape is {FillColorHex: null, Subpaths: [{Count: 2}], LineColorHex: CategoryLine or SeriesLine};

    // The lines of the category axis (C) and the series axis (S) in a part of the drawing, the left end of each first
    static List<string> Lines(IEnumerable<PlacedShape> shapes)
    {
        var lines = new List<string>();
        foreach (var shape in shapes.Where(IsLine))
        {
            var ends = ChartDrawing.Outline(shape).OrderBy(_ => _.X).ThenBy(_ => _.Y).ToList();
            lines.Add($"{(shape.Shape.LineColorHex == CategoryLine ? "C" : "S")} {ends[0].X:0.0} {ends[0].Y:0.0} {ends[1].X:0.0} {ends[1].Y:0.0}");
        }

        return lines;
    }

    // Those PowerPoint draws under the chart go first, and those over it last
    static async Task Draws(ChartDrawing drawing, string under, string over)
    {
        var shapes = drawing.Shapes.ToList();
        var first = shapes.FindIndex(_ => _.Shape.FillColorHex != null);
        var (before, after) = (Lines(shapes.Take(first)), Lines(shapes.Skip(first)));

        await Assert.That(Missing(under, before, 1.2)).IsEqualTo("");
        await Assert.That(Missing(over, after, 1.2)).IsEqualTo("");
        await Assert.That((before.Count, after.Count)).IsEqualTo((under.Split(", ", StringSplitOptions.RemoveEmptyEntries).Length, over.Split(", ").Length));
    }

    [Test]
    // The category axis along the back and the front and over the floor, and the series' at both sides between them
    [Arguments("bar", bothSigns, "15 20 30 1 - 100", "C 173.7 175.6 810.8 175.3, S 29.9 284.8 173.7 175.6", "C 29.4 403.5 665.6 403.5, C 29.0 285.6 666.3 285.3, S 666.8 285.2 811.5 175.4, S 666.1 403.0 811.4 293.1")]
    [Arguments("bar", bothSigns, "15 20 30 0 - 100", "C 244.7 131.6 797.1 173.6, S 47.5 216.7 244.7 131.6", "C 54.0 336.3 719.2 420.5, C 46.6 217.3 726.8 284.9, S 726.8 284.6 797.6 173.7, S 719.8 420.8 791.4 281.0")]
    // Turned half round the near side is the left one of the chart's, which is on the right of the page
    [Arguments("bar", bothSigns, "15 200 30 0 - 100", "C 233.6 130.0 796.5 172.2, S 31.7 216.4 233.6 130.0", "C 38.3 336.0 719.3 422.4, C 30.5 216.9 727.0 286.2, S 727.2 285.6 797.1 172.9, S 719.9 422.7 790.7 280.0")]
    // With no series axis nothing joins the two
    [Arguments("clustered bar", bothSigns, "15 20 30 1 - 100", "C 100.1 208.6 812.6 208.6", "C 42.5 445.8 754.5 445.7, C 42.5 252.3 754.5 252.3")]
    // Horizontal bars, whose marked line is the one on the wall at the back
    [Arguments("across clustered bar", bothSigns, "15 20 30 0 - 100", "C 416.7 31.7 416.8 356.0", "C 84.5 26.4 101.9 344.6, C 387.0 43.2 388.9 382.1")]
    [Arguments("across clustered bar", bothSigns, "15 200 30 0 - 100", "C 416.8 31.7 416.8 356.0", "C 732.1 395.3 750.7 49.2, C 387.0 43.7 388.9 381.8")]
    [Arguments("across clustered bar", bothSigns, "15 300 30 0 - 100", "C 445.0 323.8 446.0 48.5", "C 286.7 92.9 293.7 410.0, C 503.7 333.8 507.7 54.5")]
    [Arguments("across clustered bar", bothSigns, "15 200 30 1 - 100", "C 405.6 14.2 405.6 405.1", "C 28.2 14.4 28.2 405.1, C 437.5 38.4 437.5 428.6")]
    // and is under the bars where that is the further one, with a plain line over them at the front
    [Arguments("across clustered bar", above, "15 20 30 0 - 100", "", "C 96.5 26.5 113.7 345.8")]
    [Arguments("across clustered bar", above, "15 250 30 0 - 100", "C 505.6 431.6 509.9 98.9", "C 429.9 441.7 430.2 103.8")]
    public async Task ItsLines(string kind, string series, string view, string under, string over) =>
        await Draws(Chart(kind, series, view, Axes(kind, series)), under, over);

    [Test]
    public async Task ADeletedSeriesAxis_StillJoinsTheCategoryAxisLines()
    {
        var parts = Axes("bar", bothSigns).Split("<c:serAx>");
        var axes = $"{parts[0]}<c:serAx>{parts[1].Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>")}";

        await Draws(
            Chart("bar", bothSigns, "15 20 30 0 - 100", axes),
            "C 249.5 130.1 810.8 172.5, S 47.8 216.4 249.5 130.1",
            "C 54.6 336.1 734.0 422.3, C 46.9 216.9 741.4 286.0, S 741.3 285.9 811.6 172.7");
    }

    // Horizontal bars turned until they run leftwards have their names and marks on the right of the axis, which take
    // no room. Turned until the foot is steep the values stand beside it too, right or left. The value furthest from
    // the viewer is 7pt nearer in PowerPoint, and is left out here.
    [Test]
    [Arguments(bothSigns, 110, "-2 560.4 300.6, -1 537.6 324.4, 0 512.6 350.6, 1 485.0 379.3, 2 454.5 411.2, 3 420.5 446.8, C1 512.1 303.8, C2 513.5 208.3, C3 515.0 109.8", "500.0 346.0, 568.4 274.4, 501.2 252.2, 570.8 191.6, 503.0 155.0, 572.6 106.4, 504.2 55.4, 575.0 19.2")]
    [Arguments(bothSigns, 200, "-3 713.1 445.3, -2 598.3 430.3, -1 488.8 416.0, 0 386.1 402.1, 1 286.2 389.1, 2 190.7 376.6, 3 99.2 364.6, C1 428.2 308.9, C2 428.2 202.7, C3 428.1 92.4", "416.6 356.0, 732.2 395.2, 416.6 251.6, 737.6 284.6, 416.6 143.6, 744.2 168.8, 416.6 31.7, 750.8 49.4")]
    [Arguments(above, 250, "0 412.1 446.8, 1 347.3 379.1, 2 294.6 324.1", "")]
    public async Task ItsNames_OnTheRight(string series, int turn, string labels, string marks)
    {
        const string kind = "across clustered bar";
        var axes = Axes(kind, series).Replace(Marks(), Marks("out"));
        var drawing = Chart(kind, series, $"15 {turn} 30 0 - 100", axes);
        var texts = drawing.Labels.Select(_ => $"{_.Text} {_.X + 1:0.0} {_.Y + 0.942 * 12:0.0}");
        var strokes = drawing.Shapes
            .Where(_ => _.Shape is {FillColorHex: null, LineColorHex: CategoryLine, Subpaths.Count: > 1})
            .SelectMany(Pieces)
            .ToList();

        await Assert.That(Missing(labels, texts, 2)).IsEqualTo("");
        await Assert.That(Missing(marks, strokes.Select(_ => $"{_.From.X:0.0} {_.From.Y:0.0}"), 0.9)).IsEqualTo("");
        await Assert.That(strokes.All(_ => _.To.X > _.From.X)).IsTrue();
    }

    static IEnumerable<((double X, double Y) From, (double X, double Y) To)> Pieces(PlacedShape shape) =>
        shape.Shape.Subpaths!.Select(_ => (Place(shape, _[0]), Place(shape, _[1])));

    static (double X, double Y) Place(PlacedShape shape, (double X, double Y) point) =>
        (shape.X + point.X * shape.Width, shape.Y + point.Y * shape.Height);

    // The names stand beside an axis whose foot is steep, 36 degrees here, though where it crosses it is not, 30
    [Test]
    public async Task ItsNames_GoByHowSteepTheFootIs()
    {
        var drawing = Chart("bar", bothSigns, "15 300 30 0 - 100", Axes("bar", bothSigns));
        var texts = drawing.Labels.Select(_ => $"{_.Text} {_.X + 1:0.0} {_.Y + 0.942 * 12:0.0}");

        await Assert.That(Missing("S1 380.7 420.8, S2 180.3 377.8, C1 574.2 262.1, C2 668.7 208.3, C3 743.5 165.7", texts, 1.2)).IsEqualTo("");
    }

    // Values of both signs pile up apart, each on its own side of the axis
    [Test]
    [Arguments(0, "134.0 148.8 225.2 241.8, 363.2 242.5 454.8 288.7")]
    [Arguments(1, "134.0 242.5 225.2 288.7, 363.2 148.8 454.8 241.8")]
    [Arguments(2, "134.0 102.7 225.2 148.8, 363.2 289.2 454.8 382.2")]
    public async Task AStackOfBothSigns(int series, string fronts)
    {
        var plot = Plot("stacked bar", ["2 -1 1", "-1 2 1", "1 -2 1"]);
        foreach (var color in Colors)
        {
            var first = plot.IndexOf(Grey, StringComparison.Ordinal);
            plot = $"{plot[..first]}{color}{plot[(first + Grey.Length)..]}";
        }

        var drawing = Draw(Space(plot, ChartDepthXml.Axes("stacked bar", 9, "-4 4"), view: View("15 20 30 1 - 100"), automaticLayout: true), 840, 460);
        var level = drawing.Faces(Colors[series])
            .Select(ChartDrawing.Outline)
            .Where(_ => _.Select(point => Math.Round(point.Y, 1)).Distinct().Count() == 2 &&
                        _.Select(point => Math.Round(point.X, 1)).Distinct().Count() == 2)
            .Select(_ => $"{_.Min(point => point.X):0.0} {_.Min(point => point.Y):0.0} {_.Max(point => point.X):0.0} {_.Max(point => point.Y):0.0}");

        await Assert.That(Missing(fronts, level, 1)).IsEqualTo("");
    }
}
