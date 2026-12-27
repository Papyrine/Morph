using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// Where the box a 3-D chart stands in is on the page: its proportions, how it is turned, tilted and seen in
/// perspective, and which of its edges the axes run along. Every number is read off the tick marks in the PDF that
/// PowerPoint 16 exported of the same chart (2026-12-25): the ends of the series axis, of the value axis and of the
/// category axis, in that order.
/// </summary>
public class ChartPerspectiveTests
{
    static ChartDrawing Chart(string kind, int rows, int categories, string view, int width, int height, string gaps = "150 150") =>
        Draw(Space(Plot(kind.Replace("on ticks ", ""), Rows(rows, categories), gaps), Axes(kind, between: kind.StartsWith("on ticks", StringComparison.Ordinal) ? "midCat" : "between"), view: View(view), automaticLayout: true), width, height);

    static async Task Stands(ChartDrawing drawing, string axes)
    {
        var lines = Lines(drawing);

        await Assert.That(Missing(axes, lines, 0.6)).IsEqualTo("");
        await Assert.That(lines.Count).IsEqualTo(axes.Split(',').Length);
    }

    [Test]
    // From nearer and further, no perspective being seen from straight in front of everything
    [Arguments("15 20 30 0 - 100", 840, "724.6 442.0 789.8 309.0, 53.7 354.3 36.8 69.5, 53.7 354.4 724.6 441.8")]
    [Arguments("15 20 0 0 - 100", 840, "661.7 443.0 796.4 346.9, 43.9 384.6 44.0 112.6, 43.9 384.7 661.7 443.0")]
    [Arguments("15 20 60 0 - 100", 840, "764.0 426.9 750.6 272.3, 58.9 317.0 23.6 28.8, 58.9 317.1 763.9 426.8")]
    [Arguments("15 20 240 0 - 100", 840, "420.0 431.1 455.0 257.0, 191.9 282.0 130.4 168.5, 191.9 282.1 420.0 431.0")]
    // Turned
    [Arguments("15 0 30 0 - 100", 840, "796.4 420.8 718.1 288.6, 43.9 420.8 24.2 103.2, 43.9 420.9 796.2 420.9")]
    [Arguments("15 70 30 0 - 100", 840, "275.1 441.8 665.9 389.1, 137.7 254.2 127.4 31.0, 137.6 254.3 275.1 441.7")]
    [Arguments("15 110 30 0 - 100", 840, "174.1 389.1 564.9 441.8, 702.3 254.2 712.4 31.0, 702.2 254.3 564.9 441.7")]
    [Arguments("15 200 30 0 - 100", 840, "789.8 309.0 724.6 442.0, 789.8 308.9 805.4 45.8, 724.6 441.8 53.7 354.4")]
    [Arguments("15 290 30 0 - 100", 840, "564.9 441.8 174.1 389.1, 174.0 388.9 162.2 105.1, 564.9 441.7 702.2 254.3")]
    // Tilted, and from below, where there is neither floor nor an axis along it
    [Arguments("60 20 30 0 - 100", 840, "584.2 443.0 655.4 232.3, 189.3 311.6 165.8 222.5, 189.3 311.7 584.2 443.0")]
    [Arguments("90 20 30 0 - 100", 840, "573.8 419.7 659.6 183.6, 180.2 276.5 151.3 282.2, 180.2 276.5 573.8 419.6")]
    [Arguments("-60 20 30 0 - 100", 840, "165.8 237.4 189.3 148.3")]
    // Lower, higher, shallower and deeper, and in a narrow chart
    [Arguments("15 20 30 0 20 100", 840, "747.7 346.3 812.0 225.9, 29.9 266.5 23.0 154.7, 29.9 266.6 747.7 346.4")]
    [Arguments("15 20 30 0 200 100", 840, "517.5 442.8 557.0 393.5, 291.1 411.9 283.4 35.9, 291.1 412.0 517.5 443.0")]
    [Arguments("15 20 30 0 - 50", 840, "762.1 442.3 796.4 363.5, 43.0 348.9 24.2 44.9, 43.0 349.0 762.1 442.4")]
    [Arguments("15 20 30 0 - 500", 840, "545.0 440.4 770.6 145.7, 107.8 381.3 98.0 192.6, 107.8 381.3 545.0 440.6")]
    [Arguments("15 20 30 0 - 100", 300, "240.2 395.4 279.2 350.9, 21.0 367.6 15.2 82.3, 21.0 367.7 240.2 395.6")]
    public async Task InPerspective(string view, int width, string axes) =>
        await Stands(Chart("area", 3, 5, view, width, 460), axes);

    [Test]
    [Arguments("15 20 30 1 - 100", 840, "687.3 427.5 825.8 322.8, 12.7 427.4 12.7 138.5, 12.7 427.5 687.3 427.5")]
    [Arguments("15 30 30 1 - 100", 840, "637.7 413.0 825.3 316.0, 12.6 413.0 12.6 145.2, 12.6 413.0 637.7 413.0")]
    [Arguments("15 90 30 1 - 100", 840, "519.7 378.8 824.2 299.8, 12.3 378.5 12.3 161.1, 12.3 378.6 519.7 378.6")]
    [Arguments("15 200 30 1 - 100", 840, "152.7 427.5 14.0 322.8, 14.2 322.6 14.2 33.7, 152.7 427.5 827.3 427.5")]
    [Arguments("15 320 30 1 - 100", 840, "241.2 401.6 15.1 310.6, 15.0 310.5 15.0 59.4, 241.2 401.7 827.5 401.7")]
    [Arguments("30 20 30 1 - 100", 840, "655.5 447.5 777.8 269.2, 61.2 447.5 61.2 192.9, 61.2 447.5 655.5 447.5")]
    [Arguments("90 20 30 1 - 100", 840, "586.8 448.0 673.4 195.4, 165.8 447.9 165.8 267.6, 165.8 448.0 586.8 448.0")]
    [Arguments("-20 20 30 1 - 100", 840, "12.7 304.4 12.7 15.5")]
    [Arguments("15 20 30 1 - 500", 840, "414.9 448.1 785.6 167.4, 53.4 448.1 53.4 293.2, 53.4 448.1 414.9 448.1")]
    [Arguments("15 20 30 1 - 100", 300, "239.5 391.1 285.8 355.9, 12.7 391.1 12.7 105.1, 12.7 391.1 239.5 391.1")]
    [Arguments("15 20 30 1 100 100", 300, "239.5 338.9 285.8 303.6, 12.7 338.8 12.7 157.3, 12.7 338.9 239.5 338.9")]
    public async Task AtRightAngles(string view, int width, string axes) =>
        await Stands(Chart("bar", 3, 5, view, width, 460), axes);

    // Seen at the same turn, each fills the plot by its own proportions
    [Test]
    // A series to a row: as deep as it has rows to its categories, and as high as half of both together
    [Arguments("area", 1, 2, "699.4 442.2 755.0 336.8, 88.4 361.9 71.6 57.2, 88.4 362.0 699.4 442.4")]
    [Arguments("area", 5, 5, "554.4 442.4 635.6 333.5, 226.9 398.1 216.2 61.8, 226.9 398.1 554.4 442.4")]
    [Arguments("area", 20, 2, "409.7 442.1 572.0 274.7, 351.7 434.1 348.2 98.9, 351.7 434.1 409.7 442.4")]
    [Arguments("area", 10, 20, "618.1 442.5 669.2 364.1, 176.2 383.4 162.8 46.7, 176.2 383.5 618.1 442.4")]
    [Arguments("line", 1, 5, "685.0 442.6 708.2 400.0, 125.6 368.9 109.4 31.7, 125.6 368.9 685.0 442.4")]
    [Arguments("line", 3, 5, "601.9 442.5 660.2 356.0, 188.8 387.1 176.0 50.5, 188.8 387.1 601.9 442.4")]
    [Arguments("bar", 3, 5, "601.9 442.5 660.2 356.0, 188.8 387.1 176.0 50.5, 188.8 387.1 601.9 442.4")]
    [Arguments("surface", 5, 3, "508.5 442.3 614.0 313.4, 264.9 409.0 256.4 73.1, 264.9 409.1 508.5 442.4")]
    // With its points on the ticks it is a category fewer
    [Arguments("on ticks area", 1, 5, "774.8 429.7 798.2 374.9, 40.1 336.4 22.4 47.1, 40.1 336.5 774.8 429.8")]
    [Arguments("on ticks area", 5, 5, "582.0 442.2 671.6 315.3, 190.3 389.5 178.4 70.1, 190.3 389.6 582.0 442.4")]
    [Arguments("on ticks surface", 5, 3, "531.9 442.1 653.0 287.1, 226.5 400.5 216.2 86.7, 226.5 400.6 531.9 441.8")]
    // In one row it is as deep as a category
    [Arguments("stacked area", 3, 5, "227.4 394.6 215.6 26.7, 227.4 394.6 586.1 443.0")]
    public async Task ItsProportions(string kind, int rows, int categories, string axes) =>
        await Stands(Chart(kind, rows, categories, "15 20 30 0 100 100", 840, 460), axes);

    // Or as its bars with the gap round them
    [Test]
    [Arguments("clustered bar", 3, "15 20 30 1 - 100", "150 150", "21.1 447.0 21.1 36.3, 21.1 447.1 788.1 447.1")]
    [Arguments("clustered bar", 1, "15 20 30 1 - 100", "150 500", "36.8 447.3 36.8 95.4, 36.8 447.4 693.9 447.4")]
    [Arguments("clustered bar", 3, "15 20 30 0 - 100", "150 150", "96.1 360.7 78.2 26.0, 96.1 360.7 722.5 442.4")]
    [Arguments("clustered bar", 1, "15 20 30 0 - 100", "150 500", "104.1 365.6 87.8 53.8, 104.1 365.7 685.9 442.4")]
    [Arguments("clustered bar", 3, "15 20 30 0 100 100", "0 0", "227.5 393.9 215.6 20.2, 227.5 394.0 592.0 443.0")]
    [Arguments("clustered bar", 3, "15 20 30 0 100 100", "500 150", "227.5 393.9 215.6 20.0, 227.5 394.0 592.1 443.0")]
    [Arguments("clustered bar", 3, "15 20 30 0 100 100", "150 500", "227.4 394.9 215.6 29.9, 227.4 394.9 583.2 443.0")]
    [Arguments("stacked bar", 3, "15 20 30 0 - 100", "150 150", "98.1 361.9 80.6 33.0, 98.1 362.0 713.1 442.4")]
    [Arguments("across clustered bar", 3, "15 20 30 1 - 100", "150 150", "18.4 447.1 803.8 447.1, 18.4 447.0 18.4 26.4")]
    [Arguments("across clustered bar", 3, "15 20 30 0 - 100", "150 150", "94.9 360.0 728.0 443.0, 94.9 359.9 77.0 21.7")]
    [Arguments("across clustered bar", 3, "15 50 30 0 - 100", "150 150", "199.8 292.6 560.4 442.4, 199.8 292.6 189.8 19.1")]
    public async Task ItsBarsAndTheirGaps(string kind, int rows, string view, string gaps, string axes) =>
        await Stands(Chart(kind, rows, 5, view, 840, 460, gaps), axes);

    // A contour plot is a surface from straight above, and does not fill a plot of other proportions: this one is 13
    // rows of 17 categories, its points in the middle of them
    [Test]
    public async Task AContourPlot_KeepsItsProportions()
    {
        var drawing = Draw(Space(Plot("contour", Rows(13, 17)), Axes("contour"), view: FromAbove, automaticLayout: true), 840, 460);
        var pieces = drawing.Shapes.Where(_ => _.Shape.FillColorHex != null).ToList();
        float[] box = [pieces.Min(_ => _.X), pieces.Min(_ => _.Y), pieces.Max(_ => _.X + _.Width), pieces.Max(_ => _.Y + _.Height)];

        await Assert.That(Missing("158 17 682.2 443", [string.Join(' ', box.Select(_ => $"{_:0.0}"))], 0.6)).IsEqualTo("");
    }

    // What is nearer the viewer is drawn over what is further off, whichever way round that is
    [Test]
    [Arguments("15 20 30 0 - 100", "blue green red")]
    [Arguments("15 200 30 0 - 100", "red green blue")]
    [Arguments("15 200 30 1 - 100", "blue green red")]
    public async Task TheFurthestRow_IsDrawnFirst(string view, string order)
    {
        var series = string.Concat(Enumerable.Range(0, 3).Select(_ => Series(_, "2")));
        var plot = $"<c:bar3DChart><c:barDir val=\"col\"/><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>{series}<c:axId val=\"1\"/><c:axId val=\"2\"/><c:axId val=\"3\"/></c:bar3DChart>";
        var drawing = Draw(Space(plot, Axes("bar"), view: View(view)));
        string[] names = ["red", "green", "blue"];
        var drawn = drawing.Shapes
            .Where(_ => _.Shape.FillColorHex != null)
            .Select(_ => names[ChartDrawing.Hue(_.Shape.FillColorHex!)])
            .Distinct();

        await Assert.That(string.Join(' ', drawn)).IsEqualTo(order);
    }
}
