using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// A surface's cells: how each is split into two flat triangles, and how many pieces a whole surface may come to.
/// </summary>
public class ChartSurfaceTests
{
    // The corners where both triangles of a cell meet: PowerPoint 16 (2026-12-25) splits all of 232 cells along the
    // diagonal whose ends stand higher together, whichever corner is the highest or the lowest of the four
    [Test]
    [Arguments("4 1", "1 2", "rises")]
    [Arguments("2 1", "3 1.5", "falls")]
    [Arguments("0 1", "4 3.9", "falls")]
    [Arguments("0 3", "0 0", "falls")]
    [Arguments("3 3", "0 3", "rises")]
    public async Task ACell_IsSplitAlongItsHigherDiagonal(string front, string back, string diagonal)
    {
        var drawing = Draw(Space(Plot("contour", [front, back]), Axes("contour", bounds: "0 4", between: "midCat"), view: FromAbove));

        // On the page the first row is at the foot, so one from the front's first corner to the back's last rises
        var corners = drawing.Shapes
            .Where(_ => _.Shape.FillColorHex != null)
            .SelectMany(ChartDrawing.Outline)
            .ToList();
        var (left, right) = (corners.Min(_ => _.X), corners.Max(_ => _.X));
        var (top, foot) = (corners.Min(_ => _.Y), corners.Max(_ => _.Y));

        // Every piece is on one side or the other of the diagonal it was cut along
        bool Cuts(float from, float to) =>
            drawing.Shapes
                .Where(_ => _.Shape.FillColorHex != null)
                .Select(_ => ChartDrawing.Outline(_).ConvertAll(point => (point.X - left) * (to - from) - (point.Y - from) * (right - left)))
                .Any(_ => _.Min() < -1 && _.Max() > 1);

        var falls = !Cuts(top, foot);
        var rises = !Cuts(foot, top);
        await Assert.That(falls && rises ? "both" : falls ? "falls" : rises ? "rises" : "neither").IsEqualTo(diagonal);
    }

    // A part of it that is flat at the top of the axis is in the highest band, whose top is ten steps of 0.2 added up
    // and so a hair under 2
    [Test]
    public async Task AFlatTop_IsInTheHighestBand()
    {
        var axes = Axes("surface", bounds: "0 2").Replace("<c:majorUnit val=\"1\"/>", "<c:majorUnit val=\"0.2\"/>");
        var drawing = Draw(Space(Plot("surface", ["2 2", "2 2"]), axes, view: View("30 20 30 0 - -"), automaticLayout: true));

        await Assert.That(drawing.Shapes.Count(_ => _.Shape.FillColorHex != null)).IsEqualTo(2);
    }

    // However many points and bands a file gives it, a surface is cut into no more pieces than can be drawn
    [Test]
    public async Task ALargeSurface_IsDrawnFromFewerPoints()
    {
        var rows = Enumerable.Range(0, 200).Select(row => string.Join(' ', Enumerable.Range(0, 400).Select(_ => (row * 7 + _ * 13) % 100)));
        var drawing = Draw(Space(Plot("surface", [.. rows]), Axes("surface", bounds: "0 100"), automaticLayout: true));

        await Assert.That(drawing.Shapes.Count).IsLessThan(50_010);
        await Assert.That(drawing.Shapes.Count).IsGreaterThan(1000);
    }

    // The two sides of a ridge hide each other as the viewer goes round it
    [Test]
    [Arguments("30 20 30 0 100 100")]
    [Arguments("30 200 30 0 100 100")]
    public async Task TheFurtherSide_IsDrawnFirst(string view)
    {
        // It rises from the front row to the middle one and falls to the back
        var drawing = Draw(Space(Plot("surface", ["0 0", "4 4", "0 0"]), Axes("surface"), view: View(view), automaticLayout: true));
        var pieces = drawing.Shapes.Where(_ => _.Shape.FillColorHex != null).ToList();
        var half = pieces.Count / 2;

        await Assert.That(pieces.Take(half).Select(_ => _.Shape.FillColorHex).Distinct().Count()).IsEqualTo(1);
        await Assert.That(pieces.Skip(half).Select(_ => _.Shape.FillColorHex).Distinct().Count()).IsEqualTo(1);

        // A slope towards the viewer reaches further down the page than the one behind it
        await Assert.That(pieces.Take(half).Max(_ => _.Y + _.Height)).IsLessThan(pieces.Skip(half).Max(_ => _.Y + _.Height));
    }
}
