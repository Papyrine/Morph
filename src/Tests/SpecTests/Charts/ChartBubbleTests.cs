using static ChartXml;

/// <summary>
/// The bubbles of a bubble chart: which are drawn, how large and in what order, and what their labels say. What is
/// expected is what PowerPoint 16 drew of the same charts (2026-12-27, 80 charts).
/// </summary>
public class ChartBubbleTests
{
    const string red = "FF0000";
    const string outlined = "<a:ln w=\"25400\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill></a:ln>";

    // Points at x 1, 2, 3… and y 1 of 4, each of a size
    static string Bubbles(string sizes, string plot = "", string series = "", string? look = null, string format = "General", string along = "1 2 3", string alongFormat = "General", string axes = "", string legend = "")
    {
        var sized = sizes == "" ? "" : $"<c:bubbleSize><c:numLit>{Cache(sizes, format)}</c:numLit></c:bubbleSize>";
        return Space(
            $"""
             <c:bubbleChart><c:varyColors val="0"/>
               <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>S</c:v></c:tx>{Properties(look ?? Solid(red))}{series}
                 <c:xVal><c:numLit>{Cache(along, alongFormat)}</c:numLit></c:xVal>
                 <c:yVal><c:numLit>{Cache("1 1 1")}</c:numLit></c:yVal>
                 {sized}
               </c:ser>
               {plot}<c:axId val="1"/><c:axId val="2"/>
             </c:bubbleChart>
             """,
            axes == "" ? ValueAxis(id: "1", position: "b") + ValueAxis() : axes,
            legend);
    }

    static string Labels(string shown) =>
        $"<c:dLbls>{string.Concat(new[] {"showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"}.Select(_ => $"<c:{_} val=\"{(shown.Contains(_) ? 1 : 0)}\"/>"))}</c:dLbls>";

    static List<PlacedShape> Drawn(string space) =>
        [.. Draw(space).Shapes.Where(_ => _.Width > 1)];

    static string Looks(IEnumerable<PlacedShape> bubbles) =>
        string.Join(", ", bubbles.Select(_ => string.Create(CultureInfo.InvariantCulture, $"{_.X + _.Width / 2:0} {_.Shape.FillColorHex} {_.Shape.LineColorHex ?? "none"}")));

    // One of a size below 0 is drawn as one above, turned about as a bar under its axis is
    [Test]
    [Arguments("", "150 FF0000 none, 250 FFFFFF 000000, 350 FF0000 none")]
    [Arguments("<c:showNegBubbles/>", "150 FF0000 none, 250 FFFFFF 000000, 350 FF0000 none")]
    [Arguments("<c:showNegBubbles val=\"1\"/>", "150 FF0000 none, 250 FFFFFF 000000, 350 FF0000 none")]
    [Arguments("<c:showNegBubbles val=\"0\"/>", "150 FF0000 none, 350 FF0000 none")]
    public async Task BelowZero(string plot, string expected) =>
        await Assert.That(Looks(Drawn(Bubbles("4 -9 1", plot)))).IsEqualTo(expected);

    // Whatever the file says of turning it about, and with the outline it has
    [Test]
    [Arguments("<c:invertIfNegative val=\"0\"/>", "", "250 FFFFFF 000000")]
    [Arguments("<c:invertIfNegative val=\"1\"/>", outlined, "250 FFFFFF 0000FF")]
    public async Task BelowZero_ItIsTurnedAbout(string inverts, string line, string expected) =>
        await Assert.That(Looks([Drawn(Bubbles("4 -9 1", series: inverts, look: Solid(red) + line))[1]])).IsEqualTo(expected);

    // The largest is the furthest from 0 of those that are drawn, and has the same size on the page whatever that is
    [Test]
    [Arguments("", 0.333, 1)]
    [Arguments("<c:showNegBubbles val=\"0\"/>", 1, 0)]
    public async Task TheLargest_IsOneThatIsDrawn(string plot, double first, double second)
    {
        var whole = Drawn(Bubbles("9 9 9")).Max(_ => _.Width);
        var bubbles = Drawn(Bubbles("1 -9 -", plot));

        double Width(int at) =>
            bubbles.Where(_ => Math.Abs(_.X + _.Width / 2 - at) < 1).Sum(_ => _.Width) / whole;

        await Assert.That(Width(150)).IsEqualTo(first).Within(0.01);
        await Assert.That(Width(250)).IsEqualTo(second).Within(0.01);
    }

    // Each goes over those before it, however large
    [Test]
    [Arguments("9 1 4")]
    [Arguments("1 4 9")]
    public async Task TheyAreDrawnInTheFilesOrder(string sizes) =>
        await Assert.That(Looks(Drawn(Bubbles(sizes)))).IsEqualTo("150 FF0000 none, 250 FF0000 none, 350 FF0000 none");

    // A lit sphere is given no outline, and keeps one it has
    [Test]
    [Arguments("", "none none")]
    [Arguments(outlined, "0000FF 0000FF")]
    public async Task ASphere_HasNoOutline(string line, string expected)
    {
        var spheres = Drawn(Bubbles("4 -9", series: "<c:bubble3D val=\"1\"/>", look: Solid(red) + line));
        await Assert.That(string.Join(' ', spheres.Select(_ => _.Shape.LineColorHex ?? "none"))).IsEqualTo(expected);
    }

    // One that is not drawn has no label either
    [Test]
    [Arguments("4 -9 1", "", "4 -9 1")]
    [Arguments("4 -9 1", "<c:showNegBubbles val=\"0\"/>", "4 1")]
    [Arguments("4 0 1", "", "4 1")]
    [Arguments("4 - 1", "", "4 1")]
    public async Task ALabelOfItsSize(string sizes, string plot, string expected) =>
        await Assert.That(string.Join(' ', Draw(Bubbles(sizes, plot, Labels("showBubbleSize"))).Texts)).IsEqualTo(expected);

    // Last of what a label says, in the format of its cells unless the label has its own, which is then that of each
    [Test]
    [Arguments("showSerName showCatName showVal showBubbleSize", "", "0.00", "General", "S, 1, 1, 4.00")]
    [Arguments("showBubbleSize", "", "0.0", "General", "4.0")]
    [Arguments("showCatName", "", "General", "0.00", "1.00")]
    [Arguments("showCatName showBubbleSize", "<c:numFmt formatCode=\"0.0\" sourceLinked=\"0\"/>", "0.00", "0.00", "1.0, 4.0")]
    public async Task ItsParts(string shown, string own, string sizes, string along, string expected)
    {
        var labels = Labels(shown).Replace("<c:dLbls>", $"<c:dLbls>{own}");
        await Assert.That(Draw(Bubbles("4 9", series: labels, format: sizes, along: "1 2", alongFormat: along)).Texts.First()).IsEqualTo(expected);
    }

    // A part left unsaid is shown, and the size is one where there is any
    [Test]
    public async Task WhatIsUnsaid_IsShown()
    {
        const string labels = "<c:dLbls><c:showLegendKey val=\"0\"/></c:dLbls>";
        await Assert.That(Draw(Bubbles("4", series: labels, along: "1")).Texts.First()).IsEqualTo("S, 1, 1, 4");
        await Assert.That(Draw(Space(Bars(Series(0, "3", labels)))).Texts.First()).IsEqualTo("S0, 1, 3");
    }

    [Test]
    public async Task ATypedField_IsItsSize()
    {
        const string typed = "<c:dLbls><c:dLbl><c:idx val=\"0\"/><c:tx><c:rich><a:bodyPr/><a:p><a:fld id=\"{0}\" type=\"BUBBLESIZE\"><a:t>[SIZE]</a:t></a:fld><a:r><a:t> wide</a:t></a:r></a:p></c:rich></c:tx></c:dLbl><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";
        await Assert.That(string.Join('|', Draw(Bubbles("4 9", series: typed)).Texts)).IsEqualTo("4 wide");
    }

    // There are no more points than sizes, and the axes go by those there are. With no size at all they go by them all,
    // and nothing is drawn.
    [Test]
    [Arguments("4 9 1", 3, "0 0.5 1 1.5 2 2.5 3 3.5")]
    [Arguments("4 9", 2, "0 0.5 1 1.5 2 2.5")]
    [Arguments("", 0, "0 0.5 1 1.5 2 2.5 3 3.5")]
    public async Task ThereAreAsManyAsSizes(string sizes, int count, string numbers)
    {
        var drawing = Draw(Bubbles(sizes, axes: ValueAxis("", labels: true, id: "1", position: "b") + ValueAxis()));
        await Assert.That(drawing.Shapes.Count(_ => _.Width > 1)).IsEqualTo(count);
        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo(numbers);
    }

    // The points a legend lists are named by where they stand along the chart, as the file shows it, and so is the axis
    [Test]
    [Arguments("General", "1 2 3")]
    [Arguments("0.00", "1.00 2.00 3.00")]
    public async Task ALegendOfPoints_NamesThemByX(string format, string expected)
    {
        var space = Bubbles("4 9 1", alongFormat: format, legend: "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>").Replace("<c:varyColors val=\"0\"/>", "<c:varyColors val=\"1\"/>");
        await Assert.That(string.Join(' ', Draw(space).Texts)).IsEqualTo(expected);
    }

    [Test]
    [Arguments("0.0", "0.0 2.0 4.0")]
    [Arguments("General", "0 2 4")]
    public async Task TheAxisAlong_IsInItsFormat(string format, string expected)
    {
        var axes = ValueAxis(extra: "<c:majorUnit val=\"2\"/>", labels: true, id: "1", position: "b") + ValueAxis();
        await Assert.That(string.Join(' ', Draw(Bubbles("4 9 1", alongFormat: format, axes: axes)).Texts)).IsEqualTo(expected);
    }
}
