using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// 3-D pies: how large they are drawn, how they are lit, and where their labels and their outlines are. The numbers are
/// read off the pictures and the PDFs PowerPoint 16 exported of the same charts (2026-12-25), 840 by 460pt unless a
/// test says otherwise.
/// </summary>
public class ChartDepthPieTests
{
    const string slices = "3 2 1 1";

    static readonly string[] colors = ["4472C4", "ED7D31", "A5A5A5", "FFC000"];

    static ChartDrawing Pies(string view, string values = slices, string extra = "", bool colored = false, int width = 840, int height = 460)
    {
        var points = colored
            ? string.Concat(colors.Select((color, index) => $"<c:dPt><c:idx val=\"{index}\"/><c:bubble3D val=\"0\"/>{Properties(Solid(color))}</c:dPt>"))
            : "";
        var plot = Pie(Series(0, values, points + extra, Solid(Grey)), "pie3DChart").Replace("<c:firstSliceAng val=\"0\"/>", "");
        return Draw(Space(plot, "", view: View(view), automaticLayout: true), width, height);
    }

    // The outermost of everything drawn: left, top, right and foot
    static List<double> Ends(ChartDrawing drawing)
    {
        var places = drawing.Shapes.SelectMany(ChartDrawing.Outline).ToList();
        return [places.Min(_ => _.X), places.Min(_ => _.Y), places.Max(_ => _.X), places.Max(_ => _.Y)];
    }

    // The colour the page has at a place: of the last shape over it
    static string At(ChartDrawing drawing, double x, double y)
    {
        var shape = drawing.Shapes.LastOrDefault(_ => _.Shape.FillColorHex != null && Holds(ChartDrawing.Outline(_), x, y));
        if (shape?.Shape.Gradient?.Stops is not { } stops)
        {
            return shape?.Shape.FillColorHex ?? "";
        }

        var along = (x - shape.X) / shape.Width;
        var last = stops.First(_ => _.Position >= along);
        var first = stops.Last(_ => _.Position <= along);
        var share = last.Position > first.Position ? (along - first.Position) / (last.Position - first.Position) : 0;
        return string.Concat(Enumerable.Range(0, 3).Select(_ => ((int) (Channel(first.ColorHex, _) + share * (Channel(last.ColorHex, _) - Channel(first.ColorHex, _)))).ToString("X2")));
    }

    static bool Holds(List<(float X, float Y)> outline, double x, double y)
    {
        var inside = false;
        for (var i = 0; i < outline.Count; i++)
        {
            var (from, to) = (outline[i], outline[(i + 1) % outline.Count]);
            if (from.Y > y != to.Y > y &&
                x < from.X + (y - from.Y) / (to.Y - from.Y) * (to.X - from.X))
            {
                inside = !inside;
            }
        }

        return inside;
    }

    static int Channel(string color, int channel) =>
        Convert.ToInt32(color.Substring(channel * 2, 2), 16);

    [Test]
    [Arguments("5 0 30 0 - 100", 840, 460, "22.2 138.0 817.8 290.5")]
    [Arguments("15 0 30 0 - 100", 840, 460, "22.2 72.5 817.5 353.5")]
    [Arguments("30 0 30 0 - 100", 840, 460, "56.5 16.0 783.8 441.8")]
    [Arguments("60 0 30 0 - 100", 840, 460, "186.0 16.5 654.0 442.8")]
    [Arguments("90 0 30 0 - 100", 840, 460, "207.0 17.0 633.0 443.0")]
    [Arguments("-30 0 30 0 - 100", 840, 460, "56.5 18.2 783.8 444.0")]
    [Arguments("30 0 0 0 - 100", 840, 460, "67.2 17.0 773.0 443.0")]
    [Arguments("30 0 60 0 - 100", 840, 460, "27.8 15.2 812.0 439.8")]
    // Its depth percent, its turn and its axes at right angles count for nothing, and its height for its thickness
    [Arguments("30 0 30 0 - 500", 840, 460, "56.5 16.0 783.8 441.8")]
    [Arguments("30 90 30 0 - 100", 840, 460, "56.2 16.0 783.8 442.0")]
    [Arguments("30 0 30 1 - 100", 840, 460, "56.5 16.0 783.8 441.8")]
    [Arguments("30 0 30 0 20 100", 840, 460, "22.5 24.8 817.5 428.0")]
    [Arguments("30 0 30 0 200 100", 840, 460, "108.2 16.2 731.8 442.2")]
    [Arguments("15 0 30 0 - 100", 300, 460, "14.8 167.8 285.2 266.8")]
    [Arguments("60 0 30 0 - 100", 300, 460, "14.8 103.0 285.2 351.0")]
    [Arguments("30 0 30 0 - 100", 840, 200, "272.2 13.0 567.8 186.2")]
    public async Task IsFittedToItsRims(string view, int width, int height, string ends)
    {
        var drawn = Ends(Pies(view, width: width, height: height));
        await Assert.That(drawn.Zip(ends.Split(' ')).Max(_ => Math.Abs(_.First - double.Parse(_.Second, CultureInfo.InvariantCulture)))).IsLessThan(0.8).Because(string.Join(' ', drawn));
    }

    // To the disc that holds every slice pulled out as far as the furthest
    [Test]
    [Arguments("30 0 30 0 - 100", "<c:explosion val=\"25\"/>", "50.5 18.5 789.5 436.5")]
    [Arguments("60 0 30 0 - 100", "<c:explosion val=\"25\"/>", "185.5 20.0 654.5 438.5")]
    [Arguments("30 0 30 0 - 100", "<c:explosion val=\"100\"/>", "41.0 22.0 799.0 427.5")]
    [Arguments("30 0 30 0 - 100", "<c:dPt><c:idx val=\"1\"/><c:bubble3D val=\"0\"/><c:explosion val=\"25\"/></c:dPt>", "76.0 41.0 719.0 436.5")]
    [Arguments("30 0 30 0 - 100", "<c:dPt><c:idx val=\"1\"/><c:bubble3D val=\"0\"/><c:explosion val=\"100\"/></c:dPt>", "111.0 84.5 615.5 427.5")]
    public async Task PulledApart(string view, string explosion, string ends)
    {
        var drawn = Ends(Pies(view, extra: explosion));
        await Assert.That(drawn.Zip(ends.Split(' ')).Max(_ => Math.Abs(_.First - double.Parse(_.Second, CultureInfo.InvariantCulture)))).IsLessThan(1).Because(string.Join(' ', drawn));
    }

    // Its top, its rim and its cuts, each place as "x y colour". The turn is where the first slice starts.
    [Test]
    [Arguments("30 0 30 0 - 100", false, "", "440 20 7E7E7E, 776 194 7E7E7E, 140 224 7D7D7D, 68 242 6E6E6E, 770 266 323232, 482 350 7D7D7D, 152 368 666666, 332 428 525252, 494 434 3D3D3D")]
    [Arguments("60 0 30 0 - 100", false, "", "452 26 838383, 650 206 818181, 362 224 888888, 194 254 8E8E8E, 614 338 323232, 230 344 515151, 506 398 848484, 302 404 3B3B3B, 392 434 323232")]
    [Arguments("30 90 30 0 - 100", true, "", "350 26 E97B30, 362 26 A3A3A3, 446 146 FBBD00, 716 224 4270C1, 80 236 4270C1, 68 254 CB6B2A, 248 386 30518D, 566 416 1A2C4E, 410 434 253F6E")]
    [Arguments("30 200 30 0 - 100", true, "", "770 152 E97B30, 776 182 A3A3A3, 212 224 4270C1, 770 242 424242, 284 338 FBBD00, 446 362 876600, 632 392 664C00, 272 416 2E4E88, 308 428 A97F00")]
    [Arguments("30 0 30 0 - 100", false, "25", "380 26 7E7E7E, 56 164 7E7E7E, 56 188 323232, 782 194 7D7D7D, 530 224 323232, 110 332 6B6B6B, 404 356 7D7D7D, 266 416 585858, 410 428 424242")]
    [Arguments("30 0 30 0 - 100", false, "100", "344 26 7D7D7D, 50 152 7E7E7E, 50 170 323232, 794 170 7D7D7D, 668 206 323232, 134 344 6B6B6B, 398 368 7D7D7D, 260 416 545454, 368 416 3A3A3A")]
    public async Task IsLitFromTheLeft(string view, bool colored, string explosion, string places)
    {
        var drawing = Pies(view, extra: explosion == "" ? "" : $"<c:explosion val=\"{explosion}\"/>", colored: colored);
        foreach (var place in places.Split(", "))
        {
            var said = place.Split(' ');
            var color = At(drawing, double.Parse(said[0]), double.Parse(said[1]));
            await Assert.That(color).IsNotEqualTo("").Because(place);
            await Assert.That(Enumerable.Range(0, 3).Max(_ => Math.Abs(Channel(color, _) - Channel(said[2], _)))).IsLessThanOrEqualTo(9).Because($"{color} for {place}");
        }
    }

    // A slice without a fill leaves both its top and its rim out
    [Test]
    public async Task ASliceWithoutAFill()
    {
        var drawing = Pies("30 0 30 0 - 100", "1 1 1 1", $"<c:dPt><c:idx val=\"1\"/><c:bubble3D val=\"0\"/>{Properties(NoFill)}</c:dPt>");

        await Assert.That(string.Join(' ', new[] {(540, 110), (590, 260), (600, 400), (250, 260), (240, 400), (300, 110)}.Select(_ => At(drawing, _.Item1, _.Item2) == "" ? "clear" : "filled")))
            .IsEqualTo("filled clear clear filled filled filled");
    }

    // The width of the line between two slices, both outlined 8pt wide
    [Test]
    [Arguments("30 0 30 0 - 100", 840, 460, 3)]
    [Arguments("30 0 30 0 - 100", 420, 460, 3.3)]
    [Arguments("30 0 30 0 - 100", 300, 460, 3.3)]
    [Arguments("15 0 30 0 - 100", 840, 460, 3.1)]
    [Arguments("60 0 30 0 - 100", 840, 460, 2)]
    [Arguments("30 0 30 0 - 100", 840, 230, 1.4)]
    public async Task ItsOutlinesAreThinner(string view, int width, int height, double line)
    {
        var plot = Pie(Series(0, slices, properties: $"{Solid(Grey)}<a:ln w=\"101600\">{Solid("000000")}</a:ln>"), "pie3DChart");
        var drawing = Draw(Space(plot, "", view: View(view), automaticLayout: true), width, height);
        var lines = drawing.Shapes.Where(_ => _.Shape.LineColorHex != null).Select(_ => _.Shape.LineWidthPoints).ToList();

        await Assert.That(lines).IsNotEmpty();
        await Assert.That(lines).All(_ => Math.Abs(_!.Value - line) < 0.2);
    }

    // The middles of the labels, from the top round. All stand on the pie's top, whether that is the end that is seen
    // or not, but for those outside, which stand clear of the pie's outline.
    [Test]
    [Arguments("30", "ctr", 9, "482.7,85.2 579.0,124.8 590.7,187.6 494.5,238.0", 1)]
    [Arguments("-30", "ctr", 9, "481.3,305.0 575.2,263.0 586.2,196.7 492.4,143.6", 1)]
    [Arguments("30", "inEnd", 9, "526.9,35.9 711.1,99.7 755.2,218.9 572.2,324.8", 2.2)]
    [Arguments("30", "inEnd", 18, "524.5,39.0 708.7,100.6 752.8,219.0 569.8,322.8", 2.2)]
    [Arguments("30", "outEnd", 9, "531.1,41.3 705.5,110.8 740.5,295.3 571.3,411.0", 1.6)]
    [Arguments("30", "outEnd", 18, "533.3,36.3 707.7,110.3 742.7,297.0 573.5,417.0", 1.6)]
    [Arguments("-30", "outEnd", 9, "531.1,419.2 705.5,349.6 740.5,165.1 571.3,49.5", 1.6)]
    [Arguments("60", "outEnd", 9, "501.6,44.1 616.5,138.0 621.3,303.7 509.7,413.5", 1.6)]
    [Arguments("15", "bestFit", 9, "503.5,103.1 679.1,127.1 742.2,177.4 560.5,224.7", 3.5)]
    [Arguments("30", "", 9, "510.3,59.5 672.4,116.6 715.1,221.7 552.3,317.8", 2.6)]
    [Arguments("30", "bestFit", 18, "501.2,64.8 663.3,118.1 709.8,222.5 543.9,314.1", 2.6)]
    [Arguments("90", "", 9, "485.5,67.8 583.1,162.4 583.1,298.3 485.5,392.9", 2.6)]
    public async Task ItsLabels(string tilt, string place, int size, string middles, double within)
    {
        var drawing = Pies($"{tilt} 0 30 0 - 100", "1 1 1 1 1 1 1 1", Labels(place, size));
        await Assert.That(drawing.Labels.Count).IsEqualTo(8);

        // The right half as measured, and the left as much the other way
        foreach (var (index, middle) in middles.Split(' ').Index())
        {
            var said = middle.Split(',').Select(_ => double.Parse(_, CultureInfo.InvariantCulture)).ToList();
            var (right, left) = (drawing.Labels[index], drawing.Labels[7 - index]);
            await Assert.That((double) right.CentreX).IsEqualTo(said[0]).Within(within);
            await Assert.That((double) right.CentreY).IsEqualTo(said[1]).Within(within);
            await Assert.That((double) left.CentreX).IsEqualTo(840 - said[0]).Within(within);
            await Assert.That((double) left.CentreY).IsEqualTo(said[1]).Within(within);
        }
    }

    // One too wide for its slice stands past the rim, and the rest in theirs
    [Test]
    [Arguments("30", "620.9,97.8 730.1,302.8 437.0,326.1 131.9,335.1 199.9,106.9 409.6,59.5")]
    [Arguments("60", "564.6,121.9 609.2,324.6 430.3,380.2 240.8,340.3 264.4,134.6 411.9,60.3")]
    public async Task ItsLabels_OfNarrowSlices(string tilt, string middles)
    {
        var drawing = Pies($"{tilt} 0 30 0 - 100", "20 1 20 1 20 1", Labels("", 18));
        foreach (var (label, middle) in drawing.Labels.Zip(middles.Split(' ')))
        {
            var said = middle.Split(',').Select(_ => double.Parse(_, CultureInfo.InvariantCulture)).ToList();
            var within = label.Text == "20" ? 4.5 : 9;
            await Assert.That((double) label.CentreX).IsEqualTo(said[0]).Within(within);
            await Assert.That((double) label.CentreY).IsEqualTo(said[1]).Within(within);
        }
    }

    // One seen edge on has no top to find a place on
    [Test]
    [Arguments("0 0 30 0 - 100")]
    [Arguments("0 0 0 0 - 100")]
    [Arguments("1 0 240 0 500 100")]
    public async Task ItsLabels_SeenEdgeOn(string view)
    {
        foreach (var place in new[] {"", "ctr", "inEnd", "outEnd"})
        {
            var labels = Pies(view, extra: Labels(place, 40)).Labels;
            await Assert.That(labels.Count).IsEqualTo(4);
            await Assert.That(labels).All(_ => _.CentreX is >= 0 and <= 840 && _.CentreY is >= 0 and <= 460);
        }
    }

    static string Labels(string place, int size) =>
        $"""
         <c:dLbls>
           <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{size * 100}"><a:latin typeface="Calibri"/></a:defRPr></a:pPr></a:p></c:txPr>
           {(place == "" ? "" : $"<c:dLblPos val=\"{place}\"/>")}
           <c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>
         </c:dLbls>
         """;
}
