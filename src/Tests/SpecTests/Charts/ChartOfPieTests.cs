using static ChartXml;

/// <summary>
/// Pies of pie and bars of pie: where the two plots stand, the lines between them, and their labels. The numbers are
/// read off the PDFs PowerPoint 16 exported of the same charts (2026-12-25).
/// </summary>
public class ChartOfPieTests
{
    const string points = "8.2 3.2 1.4 1.2";

    const string line = "<c:serLines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"FF00FF\"/></a:solidFill></a:ln></c:spPr></c:serLines>";

    static ChartDrawing Drawn(string kind, int gap = 100, int size = 75, int split = 2, int width = 840, int height = 460, string extra = "", string join = line)
    {
        var names = Categories(["C1", "C2", "C3", "C4"]);
        var plot = Pie(Series(0, points, extra, "", names), "ofPieChart", $"<c:ofPieType val=\"{kind}\"/><c:gapWidth val=\"{gap}\"/><c:splitType val=\"pos\"/><c:splitPos val=\"{split}\"/><c:secondPieSize val=\"{size}\"/>{join}");
        return Draw(Space(plot, "", automaticLayout: true), width, height);
    }

    // Each slice's circle by its middle and its radius, and each piece of a bar by its edges
    static string Parts(ChartDrawing drawing) =>
        string.Join(", ", drawing.Shapes.Where(_ => _.Shape.FillColorHex != null).Select(_ => _.Shape.Subpaths == null
            ? $"{_.X:0.0} {_.Y:0.0} {_.X + _.Width:0.0} {_.Y + _.Height:0.0}"
            : $"{_.X + _.Width / 2:0.0} {_.Y + _.Height / 2:0.0} {_.Width / 2:0.0}"));

    static string Lines(ChartDrawing drawing) =>
        string.Join(", ", drawing.Strokes("FF00FF").Select(_ => $"{_.From.X:0.0} {_.From.Y:0.0} {_.To.X:0.0} {_.To.Y:0.0}"));

    static async Task Stand(string drawn, string measured, double within)
    {
        var numbers = drawn.Split([' ', ',']).Where(_ => _ != "").Select(double.Parse).ToList();
        var expected = measured.Split([' ', ',']).Where(_ => _ != "").Select(double.Parse).ToList();
        await Assert.That(numbers.Count).IsEqualTo(expected.Count);
        await Assert.That(numbers.Zip(expected).Max(_ => Math.Abs(_.First - _.Second))).IsLessThan(within).Because($"{drawn} for {measured}");
    }

    // The first pie's slices, then the second plot's, and last the slice that stands for those
    [Test]
    [Arguments("pie", 100, 75, 2, 840, 460, "192.8 230.0 181.8, 192.8 230.0 181.8, 692.7 230.0 136.3, 692.7 230.0 136.3, 192.8 230.0 181.8", "344.5 129.9 678.3 94.4, 344.5 330.1 678.3 365.6")]
    [Arguments("pie", 0, 75, 2, 840, 460, "255.7 230.0 219.0, 255.8 230.0 219.0, 639.0 230.0 164.2, 639.0 230.0 164.2, 255.8 230.0 219.0", "438.5 109.3 600.5 70.3, 438.5 350.6 600.5 389.7")]
    [Arguments("pie", 500, 75, 2, 840, 460, "107.2 230.0 96.2, 107.2 230.0 96.2, 756.8 230.0 72.2, 756.8 230.0 72.2, 107.2 230.0 96.2", "187.6 177.0 754.4 157.9, 187.6 283.0 754.4 302.1")]
    [Arguments("pie", 100, 5, 2, 840, 460, "299.5 230.0 219.0, 299.6 230.0 219.0, 748.5 230.0 10.9, 748.5 230.0 10.9, 299.6 230.0 219.0", "482.3 109.3 752.6 219.9, 482.3 350.6 752.6 240.1")]
    [Arguments("pie", 200, 50, 2, 840, 460, "174.6 230.0 163.6, 174.6 230.0 163.6, 747.2 230.0 81.8, 747.2 230.0 81.8, 174.6 230.0 163.6", "311.1 139.9 748.8 148.2, 311.1 320.1 748.8 311.8")]
    [Arguments("pie", 0, 75, 2, 300, 460, "90.4 230.0 79.4, 90.4 230.0 79.4, 229.4 230.0 59.6, 229.4 230.0 59.6, 90.4 230.0 79.4", "156.7 186.2 215.5 172.1, 156.7 273.8 215.5 287.9")]
    [Arguments("pie", 100, 75, 1, 840, 460, "192.8 230.0 181.8, 192.8 230.0 181.8, 192.8 230.0 181.7, 692.7 230.0 136.3, 192.9 230.0 181.7", "368.0 181.6 654.9 99.0, 368.0 278.4 654.9 361.0")]
    [Arguments("pie", 100, 75, 3, 840, 460, "192.8 230.0 181.8, 692.7 230.0 136.3, 692.7 230.0 136.3, 692.7 230.0 136.3, 192.8 230.0 181.8", "241.1 54.8 704.2 94.2, 241.1 405.2 704.2 365.8")]
    [Arguments("bar", 100, 75, 2, 840, 460, "283.1 230.0 219.0, 283.1 230.0 219.0, 611.6 65.8 775.9 242.6, 611.6 242.6 775.9 394.2, 283.1 230.0 219.0", "465.9 109.3 611.6 65.8, 465.9 350.6 611.6 394.2")]
    [Arguments("bar", 0, 75, 2, 840, 460, "337.9 230.0 219.0, 337.9 230.0 219.0, 556.9 65.8 721.1 242.6, 556.9 242.6 721.1 394.2, 337.8 230.0 219.0", "520.6 109.3 556.9 65.8, 520.6 350.6 556.9 394.2")]
    [Arguments("bar", 100, 5, 2, 840, 460, "359.8 230.0 219.0, 359.8 230.0 219.0, 688.3 219.0 699.2 230.8, 688.3 230.8 699.2 240.9, 359.7 230.0 219.0", "542.5 109.3 688.3 219.1, 542.5 350.6 688.3 240.9")]
    [Arguments("bar", 200, 50, 2, 840, 460, "255.7 230.0 219.0, 255.8 230.0 219.0, 693.8 120.5 803.2 238.4, 693.8 238.4 803.2 339.5, 255.8 230.0 219.0", "438.5 109.3 693.8 120.5, 438.5 350.6 693.8 339.5")]
    [Arguments("bar", 0, 75, 2, 300, 460, "112.1 230.0 101.1, 112.1 230.0 101.1, 213.2 154.2 289.0 235.8, 213.2 235.8 289.0 305.8, 112.1 230.0 101.1", "196.5 174.3 213.2 154.2, 196.5 285.7 213.2 305.8")]
    [Arguments("bar", 100, 75, 3, 840, 460, "283.1 230.0 219.0, 611.6 65.8 775.9 247.0, 611.6 247.0 775.9 326.3, 611.6 326.3 775.9 394.2, 283.1 230.0 219.0", "341.4 18.9 611.6 65.8, 341.4 441.1 611.6 394.2")]
    [Arguments("pie", 100, 175, 2, 840, 460, "136.8 230.0 125.8, 136.8 230.0 125.8, 608.8 230.0 220.2, 608.8 230.0 220.2, 136.8 230.0 125.8", "241.9 160.7 514.1 31.1, 241.9 299.3 514.1 428.9")]
    [Arguments("pie", 100, 200, 2, 840, 200, "197.5 100.0 89.0, 197.5 100.0 89.0, 553.5 100.0 178.0, 553.5 100.0 178.0, 197.5 100.0 89.0", "271.8 51.0 468.2 -56.2, 271.8 149.0 468.2 256.2")]
    [Arguments("pie", 500, 150, 2, 840, 460, "92.8 230.0 81.8, 92.8 230.0 81.8, 706.3 230.0 122.7, 706.3 230.0 122.7, 92.8 230.0 81.8", "161.1 184.9 688.7 108.6, 161.1 275.1 688.7 351.4")]
    [Arguments("bar", 100, 110, 2, 840, 460, "283.1 230.0 109.5, 283.1 230.0 109.5, 447.4 11.0 666.4 246.9, 447.4 246.9 666.4 449.0, 283.1 230.0 109.5", "374.5 169.7 447.4 11.0, 374.5 290.3 447.4 449.0")]
    [Arguments("bar", 100, 200, 2, 840, 200, "364.4 100.0 44.5, 364.4 100.0 44.5, 431.1 11.0 520.1 106.8, 431.1 106.8 520.1 189.0, 364.4 100.0 44.5", "401.5 75.5 431.1 11.0, 401.5 124.5 431.1 189.0")]
    [Arguments("bar", 500, 150, 2, 840, 460, "147.3 230.0 136.3, 147.3 230.0 136.3, 624.5 25.5 829.0 245.7, 624.5 245.7 829.0 434.5, 147.3 230.0 136.4", "261.1 154.9 624.5 25.5, 261.1 305.1 624.5 434.5")]
    [Arguments("bar", 100, 150, 2, 300, 460, "80.5 230.0 69.5, 80.5 230.0 69.5, 184.8 125.8 289.0 238.0, 184.8 238.0 289.0 334.2, 80.5 230.0 69.5", "138.5 191.7 184.8 125.8, 138.5 268.3 184.8 334.2")]
    public async Task TheTwoPlots(string kind, int gap, int size, int split, int width, int height, string parts, string lines)
    {
        var drawing = Drawn(kind, gap, size, split, width, height);
        await Stand(Parts(drawing), parts, 0.4);
        await Stand(Lines(drawing), lines, 0.4);
    }

    // Each pie shrinks about its own middle, and a bar not at all; the lines go to and from the slices as they are pulled
    [Test]
    [Arguments("pie", 100, 75, 2, 840, 460, "165.4 253.9 145.4, 202.4 195.0 145.4, 675.0 250.8 109.1, 710.3 209.2 109.1, 229.1 230.0 145.4", "350.5 149.9 695.1 101.2, 350.5 310.1 658.0 358.5")]
    [Arguments("bar", 100, 75, 2, 840, 460, "250.1 258.8 175.2, 294.8 187.8 175.2, 611.6 65.8 775.9 242.6, 611.6 242.6 775.9 394.2, 326.9 230.0 175.2", "473.1 133.5 611.6 65.8, 473.1 326.5 611.6 394.2")]
    public async Task PulledApart(string kind, int gap, int size, int split, int width, int height, string parts, string lines)
    {
        var drawing = Drawn(kind, gap, size, split, width, height, "<c:explosion val=\"25\"/>");
        await Stand(Parts(drawing), parts, 0.4);
        await Stand(Lines(drawing), lines, 0.4);
    }

    // Without c:serLines there are none, and one that says nothing of its look is black and as thin as the theme's
    // first line
    [Test]
    [Arguments("pie")]
    [Arguments("bar")]
    public async Task ItsLines(string kind)
    {
        await Assert.That(Drawn(kind, join: "").Shapes.Count(_ => _.Shape.FillColorHex == null)).IsEqualTo(0);

        var plain = Drawn(kind, join: "<c:serLines/>");
        await Assert.That(plain.Strokes("000000").Count).IsEqualTo(2);

        // Under the slices
        await Assert.That(plain.Shapes.Take(2)).All(_ => _.Shape is {LineColorHex: "000000", LineWidthPoints: 0.5});
    }

    // The middles of the labels, the last of the slice that stands for the second plot. A bar's are beside it, but for
    // those the file puts in it.
    [Test]
    [Arguments("pie", "ctr", 9, "124.7,290.1 217.4,142.5 649.2,282.2 737.6,178.2 284.2,230.2")]
    [Arguments("pie", "inEnd", 9, "69.3,338.5 237.9,68.3 614.3,323.4 772.5,137.1 359.7,230.2")]
    [Arguments("pie", "outEnd", 9, "88.1,344.9 274.1,64.2 568.6,331.5 748.2,128.9 397.9,230.2")]
    [Arguments("pie", "", 9, "111.8,327.6 261.2,88.1 588.4,311.8 728.0,148.9 370.0,230.7")]
    [Arguments("pie", "bestFit", 18, "117.2,323.1 259.1,95.6 592.3,305.8 722.9,156.4 363.4,230.7")]
    [Arguments("bar", "ctr", 9, "201.1,302.4 312.8,124.6 694.5,154.3 694.5,318.8 393.2,230.2")]
    [Arguments("bar", "inEnd", 9, "132.7,362.1 337.8,33.7 694.5,75.8 694.5,252.9 485.9,230.2")]
    [Arguments("bar", "outEnd", 9, "142.1,366.7 362.2,32.3 741.6,164.3 741.6,307.1 510.5,230.2")]
    [Arguments("bar", "", 9, "166.6,348.6 349.0,57.3 741.6,164.3 741.6,307.1 481.1,230.7")]
    [Arguments("bar", "bestFit", 18, "172.8,344.1 346.1,64.8 747.0,164.8 747.0,307.7 474.5,230.7")]
    public async Task ItsLabels(string kind, string place, int size, string middles)
    {
        var labels = Drawn(kind, extra: Labels(place, size)).Labels;
        await Assert.That(string.Join(' ', labels.Select(_ => _.Text))).IsEqualTo("8.2 3.2 1.4 1.2 2.6");
        await Stand(string.Join(' ', labels.Select(_ => $"{_.CentreX:0.0},{_.CentreY:0.0}")), middles, 1.6);
    }

    [Test]
    public async Task TheSliceOfTheRest_IsNamedOther() =>
        await Assert.That(string.Join(' ', Drawn("pie", extra: Labels("", 9).Replace("<c:showCatName val=\"0\"/>", "<c:showCatName val=\"1\"/>").Replace("<c:showVal val=\"1\"/>", "<c:showVal val=\"0\"/>")).Texts))
            .IsEqualTo("C1 C2 C3 C4 Other");

    // It is drawn last, in the colour a point after the last would have. A file that does not say varies them
    [Test]
    [Arguments("5 4 3 2 1", "4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47")]
    [Arguments("1 2 3 4 5 6 7 8", "3B64AD D26E2A 929292 E2AA00 5089BC 62993E 8FA2D4 F1A78A BFBFBF")]
    public async Task TheSliceOfTheRest_HasTheNextColour(string values, string colors)
    {
        var drawing = Draw(Space(Pie(Series(0, values, properties: ""), "ofPieChart", "<c:ofPieType val=\"pie\"/>"), "", automaticLayout: true));

        await Assert.That(string.Join(' ', drawing.Shapes.Where(_ => _.Shape.Subpaths != null).Select(_ => _.Shape.FillColorHex)))
            .IsEqualTo(colors);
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
