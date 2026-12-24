using static ChartDepthXml;
using static ChartXml;

/// <summary>
/// Where a 3-D chart's labels stand and the room they take. The numbers are read off the PDFs PowerPoint 16 exported of
/// the same charts (2026-12-25), 840 by 460pt with labels in Calibri: the ends of the axes, and where the text of a
/// label starts and its baseline.
/// </summary>
public class ChartDepthLabelTests
{
    // A label's box is 2pt wider than its text, on whichever side that ends, so it starts a point in, near enough.
    // Its line stands on this much of its size.
    static List<string> Texts(ChartDrawing drawing, int size) =>
        [.. drawing.Labels.Select(_ => $"{_.Text} {_.X + 1:0.0} {_.Y + 0.942 * size:0.0}")];

    [Test]
    // Under the axes along the foot, lower the more those slant, at 9 and at 18pt
    [Arguments("15 20 30 0 50 100", 9, 840, "730.4 429.0 792.8 294.9, 48.1 340.2 31.4 70.8, 48.1 340.3 730.4 429.2", "S1 751.1 405.4, S2 773.5 357.4, S3 792.6 316.5, 0 35.1 343.6, 4 18.2 73.8, C1 103.1 363.2, C5 648.2 434.2")]
    [Arguments("15 20 30 0 50 100", 18, 840, "715.5 413.6 774.8 285.6, 65.4 328.9 49.4 72.2, 65.4 328.9 715.5 413.6", "S1 743.1 394.6, S2 764.2 348.9, S3 782.4 309.9, 0 39.5 335.7, 4 23.4 78.7, C1 112.8 366.8, C5 632.2 434.4")]
    [Arguments("45 20 30 0 50 100", 18, 840, "592.0 414.3 656.6 233.9, 187.5 300.2 168.2 178.8, 187.5 300.2 592.0 414.2", "S1 618.5 388.3, S2 640.6 326.0, S3 661.2 268.1, 0 161.8 306.9, 4 142.4 185.5, C1 216.4 342.8, C5 540.0 434.2")]
    [Arguments("15 20 0 0 50 100", 18, 840, "651.6 414.6 780.8 322.0, 56.4 358.3 56.6 113.6, 56.4 358.4 651.6 414.8", "S1 695.4 406.1, S2 738.6 375.1, S3 781.8 344.2, 0 30.6 365.1, 4 30.5 120.2, C1 106.6 394.2, C5 583.0 439.2")]
    [Arguments("15 20 30 0 50 100", 18, 300, "226.3 271.7 260.6 239.9, 37.1 251.9 35.6 174.9, 37.1 251.9 226.3 272.0", "S1 251.8 272.9, 0 11.3 258.6, 4 9.8 181.5, C1 46.0 284.0, C5 197.4 299.8")]
    // Turned further the categories' stand beside their axis and the series' under theirs
    [Arguments("15 70 30 0 50 100", 18, 840, "291.5 413.6 670.1 362.8, 162.8 234.3 153.2 34.9, 162.8 234.4 291.5 413.8", "S1 350.9 434.7, S2 480.8 417.2, S3 603.2 400.8, 0 137.1 241.0, 4 127.6 41.4, C1 136.8 254.1, C5 238.6 396.2")]
    [Arguments("15 290 30 0 50 100", 18, 840, "557.4 413.6 178.9 362.8, 178.8 362.7 168.2 106.6, 557.4 413.8 686.6 234.4", "S1 481.2 434.7, S2 351.4 417.2, S3 229.0 400.8, 0 153.1 369.6, 4 142.3 113.2, C1 592.2 396.2, C5 694.5 254.1")]
    // Half round the values are on the right, and no room is left for them
    [Arguments("15 200 30 0 50 100", 18, 840, "764.6 285.6 705.4 413.6, 764.7 285.5 779.6 49.2, 705.4 413.6 55.2 328.9", "S1 772.1 309.9, S2 754.1 348.9, S3 733.0 394.6, 0 781.9 292.3, 4 796.8 55.8, C1 622.1 434.4, C5 102.7 366.8")]
    [Arguments("15 20 30 1 50 100", 18, 840, "671.1 395.6 801.8 296.6, 34.1 395.5 34.1 140.7, 34.1 395.6 671.1 395.6", "S1 714.5 386.0, S2 758.1 352.9, S3 801.8 319.9, 0 8.2 402.4, 4 8.2 147.3, C1 88.5 424.9, C5 598.5 424.9")]
    [Arguments("15 200 30 1 50 100", 18, 840, "172.5 400.5 38.0 298.8, 38.1 298.7 38.1 36.8, 172.5 400.5 827.3 400.5", "S1 111.7 390.4, S2 66.8 356.5, S3 22.0 322.6, 0 12.3 305.5, 4 12.3 43.3, C1 228.8 429.9, C5 752.9 429.9")]
    [Arguments("15 60 30 1 50 100", 18, 840, "554.1 363.2 824.5 282.2, 33.7 363.0 33.7 154.8, 33.7 363.0 554.1 363.0", "S1 590.9 381.0, S2 681.0 354.1, S3 771.2 327.1, 0 7.8 369.9, 4 7.8 161.4, C1 76.5 392.4, C5 493.0 392.4")]
    public async Task StandClearOfTheirAxes(string view, int size, int width, string axes, string labels)
    {
        var drawing = Draw(Space(Plot("bar", Rows(3, 5)), Axes("bar", size), view: View(view), automaticLayout: true), width, 460);

        await Assert.That(Missing(axes, Lines(drawing), 1)).IsEqualTo("");
        await Assert.That(Missing(labels, Texts(drawing, size), 2.2)).IsEqualTo("");
    }

    // Values of both signs: the category axis crosses at 0, its line all round the box there and its labels under it
    [Test]
    [Arguments("clustered bar", "2 -1 1|-1 2 -2", "15 20 30 1 - 100", "42.5 445.8 42.5 59.3, 42.5 252.5 754.2 252.5", "-2 21.6 385.9, 0 25.3 256.9, C1 155.1 271.9")]
    [Arguments("clustered bar", "2 -1 1|-1 2 -2", "15 20 30 0 - 100", "112.7 362.5 95.6 37.0, 104.4 204.0 720.8 263.0", "-2 89.1 315.1, 0 87.2 208.3, C1 190.2 232.7")]
    [Arguments("bar", "2 -1 1|-1 2 -2", "15 20 30 0 - 100", "719.7 420.8 791.0 281.6, 53.7 336.3 39.2 93.7, 46.5 217.4 726.5 285.2", "S1 751.8 383.7, S2 787.0 314.8, -2 30.4 301.6, 0 29.2 221.8, C1 140.6 247.3")]
    [Arguments("stacked bar", "2 -1 1|-1 2 -2", "15 20 30 1 - 100", "46.3 445.9 46.3 74.3, 46.3 260.1 730.5 260.1", "-2 25.4 388.5, 0 29.1 264.5, C1 154.2 279.5")]
    [Arguments("area", "2 -1 1|-1 2 -2", "15 20 30 0 - 100", "719.7 420.8 791.0 281.6, 53.7 336.3 39.2 93.7, 46.5 217.4 726.5 285.2", "S1 751.8 383.7, S2 787.0 314.8, -2 30.4 301.6, 0 29.2 221.8, C1 140.6 247.3")]
    [Arguments("line", "2 -1 1 2 -2|-1 2 -2 1 0", "15 20 30 0 - 100", "745.6 400.7 790.4 309.0, 52.2 316.0 38.6 89.7, 45.5 204.9 752.5 273.2", "S1 768.8 379.4, S2 791.0 333.7, -2 29.0 283.9, 0 28.2 209.3, C1 100.9 230.8, C5 665.7 285.4")]
    [Arguments("across clustered bar", "2 -1 1|-1 2 -2", "15 20 30 1 - 100", "27.3 429.4 780.9 429.4, 404.1 429.3 404.1 38.3", "-2 148.2 448.9, 0 401.4 448.9, C1 380.8 368.6")]
    [Arguments("across clustered bar", "2 -1 1|-1 2 -2", "15 20 30 0 - 100", "102.1 344.7 717.5 425.0, 388.9 382.1 387.2 43.3", "-2 188.8 376.8, 0 386.1 402.1, C1 365.2 332.8")]
    public async Task OfAnAxisThatCrossesHigherUp(string kind, string series, string view, string axes, string labels)
    {
        var drawing = Draw(Space(Plot(kind, series.Split('|')), Axes(kind, 12, "-3 3"), view: View(view), automaticLayout: true), 840, 460);

        await Assert.That(Missing(axes, Lines(drawing), 1.3)).IsEqualTo("");
        await Assert.That(Missing(labels, Texts(drawing, 12), 1.7)).IsEqualTo("");
    }

    // Data labels: past a bar's front face, or under it where the bar goes down, on the middle of one that is stacked,
    // beside a ribbon half way through it, and in the middle of an area
    [Test]
    [Arguments("across clustered bar", "2 1 3", "15 20 30 1 - 100", 9, "2 416.2 373.7, 1 230.1 240.7, 3 602.4 107.7")]
    [Arguments("across clustered bar", "2 1 3", "15 20 30 1 - 400", 18, "2 395.9 367.1, 1 245.2 259.5, 3 546.6 151.9")]
    [Arguments("across clustered bar", "2 1 3", "15 20 30 0 - 100", 9, "2 404.8 320.1, 1 254.4 203.2, 3 567.3 102.9")]
    [Arguments("clustered bar", "2 1 3", "15 20 30 1 - 100", 9, "2 168.8 235.8, 1 401.2 329.2, 3 633.6 142.4")]
    [Arguments("clustered bar", "2 1 3", "15 20 30 1 - 400", 18, "2 205.2 255.8, 1 369.9 321.9, 3 534.5 189.6")]
    [Arguments("clustered bar", "2 1 3", "15 20 30 0 - 100", 9, "2 213.5 191.9, 1 401.7 289.8, 3 606.4 141.8")]
    [Arguments("clustered bar", "2 1 3", "15 20 30 0 - 400", 18, "2 275.9 191.5, 1 423.8 267.6, 3 582.0 153.3")]
    [Arguments("line", "2 1 3", "15 20 30 1 - 100", 9, "2 182.1 233.8, 1 425.4 299.0, 3 668.6 168.7")]
    [Arguments("line", "2 1 3", "15 20 30 1 - 400", 18, "2 239.0 237.2, 1 425.4 287.1, 3 611.9 187.2")]
    [Arguments("line", "2 1 3", "15 20 30 0 - 100", 9, "2 202.9 187.2, 1 423.7 270.2, 3 669.8 160.6")]
    [Arguments("line", "2 1 3", "15 20 30 0 - 400", 18, "2 315.1 169.1, 1 486.3 231.6, 3 673.7 147.3")]
    [Arguments("clustered bar", "2 -1 -3", "15 20 30 1 - 100", 9, "2 168.8 142.4, -1 400.0 302.5, -3 632.4 395.9")]
    [Arguments("across clustered bar", "2 -1 -3", "15 20 30 1 - 100", 9, "2 602.4 373.7, -1 304.0 240.7, -3 117.8 107.7")]
    [Arguments("stacked bar", "2 1 3|1 1.5 0.5", "15 20 30 1 - 100", 9, "2 168.8 339.2, 1 401.2 385.9, 3 633.6 292.5, 1 168.8 199.2, 1.5 398.2 269.2, 0.5 630.6 129.1")]
    [Arguments("across stacked bar", "2 1 3|1 1.5 0.5", "15 20 30 1 - 100", 9, "2 221.8 373.7, 1 128.7 240.7, 3 314.9 107.7, 1 501.0 373.7, 1.5 358.4 240.7, 0.5 637.7 107.7")]
    [Arguments("bar", "2 1 3|3 2.5 1.5", "15 20 30 1 - 100", 9, "2 143.4 263.8, 1 364.3 322.9, 3 585.1 204.7, 3 218.9 147.4, 2.5 436.8 177.0, 1.5 657.6 236.2")]
    [Arguments("area", "2 1 3|3 2.5 1.5", "15 20 30 1 - 100", 9, "2 158.5 321.5, 1 379.4 351.1, 3 600.2 291.9, 3 234.1 234.8, 2.5 451.9 249.6, 1.5 672.8 279.1")]
    [Arguments("stacked area", "2 1 3|1 1.5 0.5", "15 20 30 1 - 100", 9, "2 184.7 327.2, 1 417.1 373.9, 3 649.5 280.5, 1 184.7 187.1, 1.5 414.1 257.1, 0.5 646.5 117.1")]
    [Arguments("clustered bar", "2 -1 -3", "15 20 30 0 - 100", 9, "2 209.8 112.3, -1 400.6 269.7, -3 605.9 372.8")]
    [Arguments("across clustered bar", "2 -1 -3", "15 20 30 0 - 100", 9, "2 562.0 345.7, -1 309.0 219.6, -3 159.4 98.1")]
    [Arguments("stacked bar", "2 1 3|1 1.5 0.5", "15 20 30 0 - 100", 9, "2 213.5 283.1, 1 401.7 343.9, 3 606.4 282.9, 1 209.8 165.5, 1.5 398.3 243.2, 0.5 608.7 133.2")]
    [Arguments("across stacked bar", "2 1 3|1 1.5 0.5", "15 20 30 0 - 100", 9, "2 252.5 320.1, 1 174.6 203.2, 3 328.3 102.9, 1 475.0 345.7, 1.5 356.9 220.6, 0.5 599.6 120.6")]
    [Arguments("bar", "2 1 3|3 2.5 1.5", "15 20 30 0 - 100", 9, "2 169.8 199.6, 1 385.0 281.6, 3 621.8 176.0, 3 266.6 98.4, 2.5 458.4 140.3, 1.5 669.0 214.4")]
    [Arguments("area", "2 1 3|3 2.5 1.5", "15 20 30 0 - 100", 9, "2 191.3 261.3, 1 401.6 313.4, 3 633.5 276.1, 3 283.9 183.5, 2.5 471.8 213.5, 1.5 677.7 260.0")]
    [Arguments("stacked area", "2 1 3|1 1.5 0.5", "15 20 30 0 - 100", 9, "2 231.5 272.8, 1 415.9 331.5, 3 617.1 272.8, 1 228.0 157.2, 1.5 412.8 233.1, 0.5 618.9 124.7")]
    // Seen from behind, bars that run across run to the left
    [Arguments("clustered bar", "2 -1 -3", "15 340 30 0 - 100", 9, "2 225.6 148.4, -1 433.1 277.7, -3 621.6 336.1")]
    [Arguments("across clustered bar", "2 -1 -3", "15 340 30 0 - 100", 9, "2 595.0 327.3, -1 350.0 227.2, -3 179.9 115.4")]
    [Arguments("clustered bar", "2 -1 -3", "15 160 30 0 - 100", 9, "2 590.3 98.0, -1 404.5 249.2, -3 207.6 347.1")]
    [Arguments("across clustered bar", "2 -1 -3", "15 160 30 0 - 100", 9, "2 261.2 331.6, -1 506.4 208.8, -3 652.6 90.3")]
    [Arguments("clustered bar", "2 -1 -3", "15 200 30 0 - 100", 9, "2 630.3 130.9, -1 428.6 256.4, -3 246.8 313.4")]
    [Arguments("across clustered bar", "2 -1 -3", "15 200 30 0 - 100", 9, "2 259.9 314.1, -1 497.9 216.0, -3 664.2 106.7")]
    [Arguments("clustered bar", "2 -1 -3", "15 60 30 0 - 100", 9, "2 262.6 89.8, -1 339.9 244.1, -3 432.8 363.0")]
    [Arguments("across clustered bar", "2 -1 -3", "15 60 30 0 - 100", 9, "2 427.2 322.3, -1 306.7 199.3, -3 247.6 91.6")]
    public async Task OfItsValues(string kind, string series, string view, int size, string labels)
    {
        var shown =
            $"""
             <c:dLbls>
               <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{size * 100}"><a:latin typeface="Calibri"/></a:defRPr></a:pPr></a:p></c:txPr>
               <c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>
             </c:dLbls>
             """;
        var plot = Plot(kind, series.Split('|')).Replace("<c:cat>", $"{shown}<c:cat>");
        var bounds = series.Contains('-') ? "-4 4" : "0 4";
        var drawing = Draw(Space(plot, Axes(kind, bounds: bounds), view: View(view), automaticLayout: true), 840, 460);

        await Assert.That(Missing(labels, Texts(drawing, size), 2)).IsEqualTo("");
    }
}
