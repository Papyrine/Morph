using static ChartXml;

/// <summary>
/// The boxes a chart's data labels are set in: how they wrap and are cut short, how far they stand from their points,
/// and how they are turned. Every expected line and distance is read off PowerPoint 16's PDFs, which outline a
/// label's box (2026-12-25), Calibri at 12pt. The charts are 420 by 300, their plot from 42 to 378 and from 30
/// to 270, so with the axis at 0 to 4 a unit is 60pt and the middle of three columns is over 210.
/// </summary>
public class ChartDataLabelBoxTests
{
    const string alphabet = "Alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november oscar papa quebec romeo sierra tango uniform victor whiskey xray yankee zulu";

    // A line of Calibri at 12pt
    const float line = 14.65f;

    static string Words(int count)
    {
        var words = alphabet.Split(' ');
        return string.Join(' ', Enumerable.Range(0, count).Select(_ => words[_ % words.Length]));
    }

    // The second point's label, saying this
    static string Typed(string text, string body = "<a:bodyPr/>", string place = "", int size = 12, string after = "") =>
        $"""
         <c:dLbls>
           <c:dLbl>
             <c:idx val="1"/>
             <c:tx><c:rich>{body}<a:p><a:pPr><a:defRPr sz="{size * 100}"><a:latin typeface="Calibri"/></a:defRPr></a:pPr><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx>
             <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
             {(place == "" ? "" : $"<c:dLblPos val=\"{place}\"/>")}
             <c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>
             {after}
           </c:dLbl>
           <c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>
         </c:dLbls>
         """;

    // Every point's label: its value, or its series' name
    static string Every(string place = "", int size = 12, bool name = false) =>
        $"""
         <c:dLbls>
           <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{size * 100}"><a:latin typeface="Calibri"/></a:defRPr></a:pPr></a:p></c:txPr>
           {(place == "" ? "" : $"<c:dLblPos val=\"{place}\"/>")}
           <c:showLegendKey val="0"/><c:showVal val="{(name ? 0 : 1)}"/><c:showCatName val="0"/><c:showSerName val="{(name ? 1 : 0)}"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>
         </c:dLbls>
         """;

    static string Sized(double width, double height) =>
        string.Create(
            CultureInfo.InvariantCulture,
            $"<c:extLst><c:ext uri=\"{{CE6537A1-D6FC-4f65-9D91-7224C49458BB}}\" xmlns:c15=\"http://schemas.microsoft.com/office/drawing/2012/chart\"><c15:layout><c:manualLayout><c:w val=\"{width}\"/><c:h val=\"{height}\"/></c:manualLayout></c15:layout></c:ext></c:extLst>");

    static ChartLabel Column(string label, float width = 420, float height = 300, string values = "1 2 3") =>
        Draw(Space(Bars(Series(0, values, label))), width, height).Labels.Single();

    // A label's box is a fifth of its chart's width at most and half of its height, and its text 6pt less wide and
    // 3pt less high
    [Test]
    [Arguments(6, 3)]
    [Arguments(12, 5)]
    public async Task ALongLabel_Wraps(int words, int lines)
    {
        var label = Column(Typed(Words(words)));

        await Assert.That(label.Text).IsEqualTo(Words(words));
        await Assert.That(label.Height).IsEqualTo(lines * line).Within(0.1f);
        await Assert.That(label.CentreX).IsEqualTo(210).Within(0.1f);
        await Assert.That(label.Y + label.Height).IsEqualTo(150 - 4.5f).Within(0.1f);
        await Assert.That(label.Properties.FontSizePoints).IsEqualTo(12);
    }

    // Seven W's are 74.7pt, which goes into 74.8 and not into 74
    [Test]
    [Arguments(404, 1)]
    [Arguments(400, 2)]
    public async Task ALabelsWidth(int width, int lines) =>
        await Assert.That(Column(Typed("WWWWWWW"), width).Height).IsEqualTo(lines * line).Within(0.1f);

    // Ten lines go into the 147pt a chart of 300 leaves, five of 24pt, and four of a chart of 150
    [Test]
    [Arguments(12, 420, 300, 30, 10, "sierra tango uniform victor…")]
    [Arguments(24, 420, 300, 6, 5, "charlie delta echo…")]
    [Arguments(24, 640, 300, 12, 5, "golf hotel india juliet…")]
    [Arguments(12, 200, 150, 6, 4, "bravo charlie delta…")]
    public async Task ALabelDeeperThanHalfItsChart_IsCutShort(int size, float width, float height, int words, int lines, string ending)
    {
        var label = Column(Typed(Words(words), size: size), width, height);

        await Assert.That(label.Text).EndsWith(ending);
        await Assert.That(label.Height).IsEqualTo(lines * line * size / 12).Within(0.3f);
    }

    // The room is 55.7pt here, which holds no "november…", and the ellipsis goes over the word's end
    [Test]
    public async Task AnEllipsisWithoutRoom_TakesLetters()
    {
        var label = Column(Typed(Words(30), "<a:bodyPr lIns=\"180000\" tIns=\"90000\" rIns=\"180000\" bIns=\"90000\"/>"));

        await Assert.That(label.Text).EndsWith("lima mike novembe…");
        await Assert.That(label.Height).IsEqualTo(9 * line).Within(0.1f);
    }

    // PowerPoint keeps a label told not to wrap in one line, and places it as if it were a fifth of the chart wide
    [Test]
    public async Task ALabelThatDoesNotWrap()
    {
        const string body = "<a:bodyPr wrap=\"none\"/>";
        var above = Column(Typed(Words(8), body));
        await Assert.That(above.Text).IsEqualTo(Words(8));
        await Assert.That(above.Height).IsEqualTo(line).Within(0.1f);
        await Assert.That(above.Width).IsEqualTo(234.4f).Within(2);
        await Assert.That(above.CentreX).IsEqualTo(210).Within(0.1f);

        var axes = CategoryAxis(position: "l") + ValueAxis(position: "b");
        var beside = Draw(Space(Bars(Series(0, "1 4 3", Typed(Words(8), body)), direction: "bar"), axes), 420, 300).Labels.Single();
        await Assert.That(beside.CentreX).IsEqualTo(378).Within(0.1f);
    }

    // A label resized keeps its size, however little is in it, and its text is in its middle
    [Test]
    [Arguments(0.4, 0.4, "echo foxtrot golf hotel", 60)]
    [Arguments(0.1, 0.4, "echo foxtrot golf…", 60)]
    public async Task AResizedLabel(double width, double height, string ending, float middle)
    {
        var label = Column(Typed(Words(8), after: Sized(width, height)), values: "1 3 2");

        await Assert.That(label.Text).EndsWith(ending);
        await Assert.That(label.CentreX).IsEqualTo(210).Within(0.1f);
        await Assert.That(label.CentreY).IsEqualTo(middle).Within(0.1f);
        await Assert.That(label.Width).IsEqualTo((float) (width * 420) - 6).Within(0.1f);
    }

    // The box is the largest that goes turned into a fifth of the chart's width and half its height. At the chart's
    // edge it is the corner it is turned to that is held.
    [Test]
    [Arguments("rot=\"5400000\"", 90, 8, 420, 2, 127.1f)]
    [Arguments("rot=\"-5400000\"", -90, 8, 420, 2, 127.1f)]
    [Arguments("rot=\"0\" vert=\"vert270\"", -90, 8, 420, 2, 127.1f)]
    [Arguments("rot=\"600000\"", 10, 30, 640, 8, 136.8f)]
    [Arguments("rot=\"1200000\"", 20, 30, 640, 8, 142.5f)]
    [Arguments("rot=\"-1800000\"", -30, 30, 640, 8, 140.6f)]
    [Arguments("rot=\"2700000\"", 45, 30, 640, 5, 115.1f)]
    [Arguments("rot=\"3600000\"", 60, 30, 640, 4, 140.9f)]
    [Arguments("rot=\"4500000\"", 75, 30, 640, 6, 146.3f)]
    public async Task ATurnedLabel(string turn, double degrees, int words, float width, int lines, float down)
    {
        var label = Column(Typed(Words(words), $"<a:bodyPr {turn}/>"), width, values: "1 4 3");

        await Assert.That(label.Rotation).IsEqualTo(degrees).Within(0.01);
        await Assert.That(label.Height).IsEqualTo(lines * line).Within(0.1f);
        await Assert.That(label.CentreX).IsEqualTo(width / 2).Within(0.1f);
        await Assert.That(label.CentreY).IsEqualTo(down / 2).Within(0.5f);
    }

    [Test]
    public async Task ATurnedLabel_StandsOnItsPoint()
    {
        var label = Column(Typed("Alpha", "<a:bodyPr rot=\"-5400000\" vert=\"horz\"/>"));

        // 28pt of text and 6 round it, up the page
        await Assert.That(label.CentreY).IsEqualTo(150 - 3 - (label.Width - 2 + 6) / 2).Within(0.1f);
        await Assert.That(label.Width).IsEqualTo(30.1f).Within(0.5f);
    }

    // 3pt from the marker's edge, and from the edge of one of 5pt where there is none
    [Test]
    [Arguments("none", 5, 5)]
    [Arguments("circle", 2, 2)]
    [Arguments("circle", 10, 10)]
    [Arguments("diamond", 40, 40)]
    public async Task ALineLabel_IsClearOfItsMarker(string symbol, int size, float taken)
    {
        foreach (var (place, side) in new[] {("t", (0, -1)), ("b", (0, 1)), ("l", (-1, 0)), ("r", (1, 0)), ("ctr", (0, 0))})
        {
            var series = LineSeries(0, "1 2 3", $"<c:marker><c:symbol val=\"{symbol}\"/><c:size val=\"{size}\"/></c:marker>{Every(place)}");
            var label = Draw(Space(Lines(series)), 420, 300).Label("2");
            var away = 3 + taken / 2;

            // The label's text is 6.1pt wide in a box 2pt wider
            await Assert.That(label.CentreX).IsEqualTo(210 + side.Item1 * (away + 3 + label.Width / 2 - 1)).Within(1.1f);
            await Assert.That(label.CentreY).IsEqualTo(150 + side.Item2 * (away + 1.5f + line / 2)).Within(0.1f);
        }
    }

    // A bubble's label is 5.5pt off it, and not on it
    [Test]
    [Arguments("t", -1)]
    [Arguments("b", 1)]
    public async Task ABubblesLabel_IsClearOfIt(string place, int side)
    {
        var series = ScatterSeries(0, "1,2 2,2").Replace("<c:xVal>", $"{Every(place)}<c:xVal>").Replace("</c:yVal>", "</c:yVal><c:bubbleSize><c:numRef><c:numCache>" + Cache("1 4") + "</c:numCache></c:numRef></c:bubbleSize>");
        var plot = Scatter(series).Replace("scatterChart", "bubbleChart").Replace("<c:scatterStyle val=\"lineMarker\"/>", "");
        var drawing = Draw(Space(plot, ValueAxis(id: "1", position: "b") + ValueAxis()), 420, 300);
        var bubbles = drawing.Shapes.Where(_ => _.Height > 1).OrderBy(_ => _.Height).ToList();

        await Assert.That(bubbles.Count).IsEqualTo(2);
        foreach (var (bubble, label) in bubbles.Zip(drawing.Labels.OrderBy(_ => _.X)))
        {
            await Assert.That(Math.Abs(label.CentreY - 150)).IsEqualTo(bubble.Height / 2 + 5.5f + 1.5f + line / 2).Within(0.2f);
            await Assert.That(Math.Sign(label.CentreY - 150)).IsEqualTo(side);
        }
    }

    // The bars are 1.2pt and 24 long, and an 18pt label 25pt high: it is 3pt clear of the bar's foot, whatever the
    // end it belongs at. In a stack it keeps its place.
    [Test]
    [Arguments("ctr", 0.02, false, 3)]
    [Arguments("inEnd", 0.02, false, 3)]
    [Arguments("inEnd", 0.4, false, 3)]
    [Arguments("ctr", 0.4, false, 3)]
    [Arguments("inEnd", 0.6, false, 8)]
    [Arguments("ctr", 0.6, false, 5.5)]
    [Arguments("inEnd", 0.4, true, -4)]
    [Arguments("ctr", 0.4, true, -0.5)]
    public async Task ABarShorterThanItsLabel(string place, double value, bool stacks, double clear)
    {
        foreach (var sign in new[] {1, -1})
        {
            var values = string.Create(CultureInfo.InvariantCulture, $"{value * sign}");
            var axes = CategoryAxis() + ValueAxis("<c:max val=\"4\"/><c:min val=\"-4\"/>");
            var plot = Bars(Series(0, values, Every(place, 18)), stacks ? "stacked" : "clustered");
            var label = Draw(Space(plot, axes), 840, 600).Labels.Single();
            var near = sign > 0 ? 300 - (label.Y + label.Height) : label.Y - 300;

            await Assert.That(near - 1.5).IsEqualTo(clear).Within(0.05);
        }
    }

    // An area is named once, in its middle, and a point of it given a label of its own has that
    [Test]
    [Arguments("1 2 3", 210, 210)]
    [Arguments("1 2 3 4", 210, 195)]
    public async Task AnAreasName_IsInItsMiddle(string values, float x, float y)
    {
        var label = Draw(Space(Areas(Series(0, values, Every(name: true)))), 420, 300).Labels.Single();

        await Assert.That(label.Text).IsEqualTo("S0");
        await Assert.That(label.CentreX).IsEqualTo(x).Within(0.1f);
        await Assert.That(label.CentreY).IsEqualTo(y).Within(0.1f);
    }

    [Test]
    public async Task ASmallerSheetsLabels_BreakAlike()
    {
        var chart = Read(Space(Bars(Series(0, "1 2 3", Typed(Words(30))))));
        var (whole, half) = (ChartDrawing.Of(chart, 420, 300).Labels.Single(), ChartDrawing.Of(chart, 210, 150, 0.5).Labels.Single());

        await Assert.That(half.Text).IsEqualTo(whole.Text);
        await Assert.That(half.Height).IsEqualTo(whole.Height / 2).Within(0.1f);
        await Assert.That(half.CentreY).IsEqualTo(whole.CentreY / 2).Within(0.1f);
    }

    [Test]
    public async Task InHtml()
    {
        static string Html(string body, int size)
        {
            var text = $"<c:txPr>{body}<a:p><a:pPr><a:defRPr sz='{size}'/></a:pPr></a:p></c:txPr>";
            var bytes = ChartPackage.Change(
                "word/chart_anchored/input.docx",
                _ => Regex.Replace(_, "<c:dLbls><c:txPr>.*?</c:txPr>", $"<c:dLbls>{text}").Replace("<c:showCatName val=\"0\"/>", "<c:showCatName val=\"1\"/>"));
            return DocumentConverter.ConvertToHtml(new MemoryStream(bytes));
        }

        await Assert.That(Regex.Matches(Html("<a:bodyPr rot='-5400000' vert='horz'/>", 900), "<g transform=\"rotate\\(-90 [\\d.]+ [\\d.]+\\)\"><foreignObject [^>]*><div [^>]*>Q\\d, ").Count).IsEqualTo(8);
        await Assert.That(Regex.Matches(Html("<a:bodyPr/>", 4800), "white-space: normal; text-align: center;[^>]*>Q\\d, ").Count).IsEqualTo(8);
    }
}
