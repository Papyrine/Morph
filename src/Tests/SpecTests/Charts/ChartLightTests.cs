using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// How a 3-D chart's faces are shaded: by a light, so by the way each is turned to it. The colours are read off the
/// pictures PowerPoint 16 exported of the same charts (2026-12-25).
/// </summary>
public class ChartLightTests
{
    // How far apart two colours are, in the channel they are furthest apart in
    static int Apart(string left, string right) =>
        Enumerable.Range(0, 3).Max(_ => Math.Abs(Convert.ToInt32(left.Substring(_ * 2, 2), 16) - Convert.ToInt32(right.Substring(_ * 2, 2), 16)));

    static double Area(PlacedShape shape)
    {
        var outline = ChartDrawing.Outline(shape);
        return Math.Abs(outline.Select((_, index) => _.X * (double) outline[(index + 1) % outline.Count].Y - outline[(index + 1) % outline.Count].X * (double) _.Y).Sum()) / 2;
    }

    // One bar that fills its box, a cube, its faces from the largest
    [Test]
    [Arguments("808080", "15 30 0 0 100 100", "7F7F7F 525252 626262")]
    [Arguments("808080", "15 300 0 0 100 100", "525252 7F7F7F 626262")]
    [Arguments("808080", "45 165 0 0 100 100", "626262 7F7F7F 525252")]
    [Arguments("808080", "60 210 0 0 100 100", "626262 7F7F7F 525252")]
    [Arguments("808080", "-30 30 0 0 100 100", "828282 323232 525252")]
    // At right angles it is lit from one side, whichever way it is turned
    [Arguments("808080", "15 20 30 1 100 100", "7F7F7F 525252 626262")]
    [Arguments("808080", "15 200 30 1 100 100", "838383 323232 626262")]
    [Arguments("4472C4", "15 20 0 0 100 100", "4471C5 345695 2A487D")]
    [Arguments("FFFFFF", "45 160 0 0 100 100", "C1C1C1 FFFFFF A3A3A3")]
    [Arguments("000000", "15 20 0 0 100 100", "000000 000000 000000")]
    public async Task ABarsFaces(string color, string view, string faces)
    {
        var drawing = Draw(Space(Plot("bar", ["4"], "0 0", color), view: View(view)));
        var seen = drawing.Shapes.Where(_ => _.Shape.FillColorHex != null).OrderByDescending(Area).ToList();

        await Assert.That(seen.Count).IsEqualTo(3);
        if (color == "4472C4")
        {
            // Its top and its side are nearly as large
            seen = [seen[0], .. seen.Skip(1).OrderByDescending(_ => _.Shape.FillColorHex)];
        }

        await Assert.That(seen.Zip(faces.Split(' ')).Max(_ => Apart(_.First.Shape.FillColorHex!, _.Second))).IsLessThanOrEqualTo(4).Because(string.Join(' ', seen.Select(_ => _.Shape.FillColorHex)));
    }

    // A flat surface that rises so steeply, that way round, seen from 60 degrees up: it is lit over the viewer's right shoulder
    [Test]
    [Arguments(0, 0, "85")]
    [Arguments(20, 0, "80")]
    [Arguments(20, 90, "66")]
    [Arguments(20, 180, "82")]
    [Arguments(20, 270, "B1")]
    [Arguments(20, 300, "BE")]
    [Arguments(40, 30, "56")]
    [Arguments(40, 120, "52")]
    [Arguments(40, 210, "8D")]
    [Arguments(40, 300, "9A")]
    [Arguments(60, 0, "54")]
    [Arguments(60, 90, "32")]
    [Arguments(60, 180, "74")]
    [Arguments(60, 270, "87")]
    [Arguments(75, 270, "7B")]
    public async Task ASurfacesSlope(int steep, int way, string grey)
    {
        // Three rows of three categories in a box 1 across, 1 deep and 3 high
        var rise = Math.Tan(steep * Math.PI / 180) / 3;
        var (across, back) = Math.SinCos(way * Math.PI / 180);
        List<string> rows =
        [
            .. Enumerable.Range(-1, 3).Select(row =>
                string.Join(' ', Enumerable.Range(-1, 3).Select(_ => Math.Max(0, 10 * (0.5 + rise * across * _ / 3 + rise * back * row / 3)).ToString("R", CultureInfo.InvariantCulture))))
        ];
        var drawing = Draw(Space(Plot("surface", rows), Axes("surface", bounds: "0 10"), view: View("60 0 0 0 300 100"), automaticLayout: true));
        var colors = drawing.Shapes.Select(_ => _.Shape.FillColorHex).OfType<string>().Distinct().ToList();

        await Assert.That(colors.Max(_ => Apart(_, grey + grey + grey))).IsLessThanOrEqualTo(2).Because(string.Join(' ', colors));
    }
}
