using static ChartXml;

/// <summary>
/// The boxes a chart's data labels, titles and legend are drawn in, where the file fills or outlines them
/// (<c>c:spPr</c>), and where a layout puts a title or a legend. Every place is PowerPoint 16's, read off its PDF of the
/// same chart, 420 by 300pt (2026-12-25).
/// </summary>
public class ChartShapeTests
{
    const string fill = "FFF2CC";

    const string flags = "<c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/>";

    static readonly string shape = $"<c:spPr>{Solid(fill)}<a:ln w=\"12700\">{Solid("00B050")}</a:ln></c:spPr>";

    static string Look(string properties, string body = "<a:bodyPr/>") =>
        $"<c:txPr>{body}<a:p><a:pPr>{properties}</a:pPr></a:p></c:txPr>";

    static string Size(int size) =>
        $"<a:defRPr sz=\"{size}00\" b=\"0\"><a:latin typeface=\"Calibri\"/></a:defRPr>";

    static string Title(int size = 24, string body = "<a:bodyPr/>", string layout = "") =>
        $"<c:title><c:tx><c:rich>{body}<a:p><a:pPr>{Size(size)}</a:pPr><a:r><a:t>Title here</a:t></a:r></a:p></c:rich></c:tx>{layout}<c:overlay val=\"0\"/>{shape}</c:title>";

    static string Layout(string at, string size = "", bool edge = true)
    {
        var parts = $"{at} {size}".Split(' ', StringSplitOptions.RemoveEmptyEntries).Zip("xywh", (value, name) => $"<c:{name} val=\"{value}\"/>");
        return $"<c:layout><c:manualLayout>{(edge ? "<c:xMode val=\"edge\"/><c:yMode val=\"edge\"/>" : "")}{string.Concat(parts)}</c:manualLayout></c:layout>";
    }

    // The box behind something as its left, top, right and bottom
    static string Box(ChartDrawing drawing) =>
        string.Join(' ', drawing.Filled(fill).SelectMany(_ => new[] {_.X, _.Y, _.X + _.Width, _.Y + _.Height}).Select(_ => Math.Round(_, 1).ToString("0.0", CultureInfo.InvariantCulture)));

    static async Task BoxIs(ChartDrawing drawing, string expected, float within = 0.25f)
    {
        static List<float> Sides(string box) =>
            [.. box.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(_ => float.Parse(_, CultureInfo.InvariantCulture))];

        var sides = Sides(Box(drawing));
        await Assert.That(sides.Count).IsEqualTo(4);
        foreach (var (side, place) in sides.Zip(Sides(expected)))
        {
            await Assert.That(side).IsEqualTo(place).Within(within);
        }
    }

    static ChartDrawing Titled(string title) =>
        Draw(Space(Bars(Series(0, "1 2 3")), automaticLayout: true).Replace("<c:autoTitleDeleted val=\"1\"/>", title), 420, 300);

    static ChartDrawing Keyed(int count, string position, int size, string layout = "", bool lines = false)
    {
        var series = string.Concat(Enumerable.Range(0, count).Select(_ => (lines ? LineSeries(0, "1 2") : Series(0, "1 2")).Replace(">S0<", $">Name {_}<")));
        var legend = $"<c:legend><c:legendPos val=\"{position}\"/>{layout}<c:overlay val=\"0\"/>{shape}{Look(Size(size))}</c:legend>";
        return Draw(Space(lines ? Lines(series) : Bars(series), "", legend, automaticLayout: true), 420, 300);
    }

    // A label's box is 3pt wider than its text at each side, and stands 3pt clear of its bar
    [Test]
    [Arguments(12, 18.2, 17.65)]
    [Arguments(24, 30.3, 32.3)]
    public async Task ALabelsBox(int size, double width, double height)
    {
        var labels = $"<c:dLbls>{shape}{Look(Size(size))}<c:dLblPos val=\"outEnd\"/>{flags}</c:dLbls>";
        var drawing = Draw(Space(Bars(Series(0, "20", labels)), CategoryAxis() + ValueAxis("<c:max val=\"40\"/><c:min val=\"0\"/>")));
        var box = drawing.Filled(fill).Single();
        var label = drawing.Label("20");

        await Assert.That(box.Width).IsEqualTo((float) width).Within(0.1f);
        await Assert.That(box.Height).IsEqualTo((float) height).Within(0.1f);
        await Assert.That(box.Y + box.Height).IsEqualTo(250 - 3).Within(0.1f);
        await Assert.That(box.X + box.Width / 2).IsEqualTo(label.CentreX).Within(0.1f);
        await Assert.That(box.Y + box.Height / 2).IsEqualTo(label.CentreY).Within(0.1f);
        await Assert.That(box.Shape.LineColorHex).IsEqualTo("00B050");
        await Assert.That(box.Shape.LineWidthPoints).IsEqualTo(1);
    }

    // A point's label with a format, a shape or a look of its own takes none of the three from its series, but its
    // separator; one with none takes all of them, and of a text typed over it only what its runs say
    [Test]
    [Arguments("", "", "S0; 2.00", "Calibri 18 FF0000 bold", fill)]
    [Arguments("<c:numFmt formatCode=\"0.0\" sourceLinked=\"0\"/>", "", "S0; 2.0", "Calibri 9 000000", "")]
    [Arguments("shape", "", "S0; 2", "Calibri 9 000000", "DDEBF7")]
    [Arguments("look", "", "S0; 2", "Calibri 12 000000", "")]
    [Arguments("", "/", "S0/2.00", "Calibri 18 FF0000 bold", fill)]
    [Arguments("shape", "/", "S0/2", "Calibri 9 000000", "DDEBF7")]
    [Arguments("typed", "", "typed", "Calibri 18 FF0000 bold", fill)]
    [Arguments("typed shape", "", "typed", "Arial 18 000000", "DDEBF7")]
    [Arguments("typed look", "", "typed", "Arial 18 000000", "")]
    [Arguments("typed12 shape", "", "typed", "Calibri 12 000000", "DDEBF7")]
    [Arguments("typed12", "", "typed", "Calibri 18 FF0000 bold", fill)]
    [Arguments("run", "", "typed", "Calibri 12 FF0000", fill)]
    [Arguments("<c:spPr/>", "", "S0; 2", "Calibri 9 000000", "")]
    [Arguments("empty", "", "S0; 2", "Arial 18 000000", "")]
    public async Task APointsLabel_TakesItsSeriesLookOrNoneOfIt(string own, string separator, string text, string look, string filled)
    {
        static string Typed(string defaults, string run = "") =>
            $"<c:tx><c:rich><a:bodyPr rot=\"-5400000\"/><a:p>{(defaults == "" ? "" : $"<a:pPr>{defaults}</a:pPr>")}<a:r>{run}<a:t>typed</a:t></a:r></a:p></c:rich></c:tx>";

        var parts = own.Split(' ').Select(_ => _ switch
        {
            "shape" => $"<c:spPr>{Solid("DDEBF7")}</c:spPr>",
            "look" => Look(Size(12)),
            "empty" => "<c:txPr><a:bodyPr/><a:p><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>",
            "typed" => Typed(""),
            "typed12" => Typed(Size(12)),
            "run" => Typed("", "<a:rPr sz=\"1200\" b=\"0\"/>"),
            _ => _
        });
        var names = flags.Replace("showSerName val=\"0\"", "showSerName val=\"1\"");
        var content = own.StartsWith('<') ? own : string.Concat(parts);
        var label = $"<c:dLbl><c:idx val=\"0\"/>{content}{names}{(separator == "" ? "" : $"<c:separator>{separator}</c:separator>")}</c:dLbl>";
        var series = Look($"<a:defRPr sz=\"1800\" b=\"1\">{Solid("FF0000")}</a:defRPr>");
        var labels = $"<c:dLbls>{label}<c:numFmt formatCode=\"0.00\" sourceLinked=\"0\"/>{shape}{series}{names}<c:separator>; </c:separator></c:dLbls>";
        var drawing = Draw(Space(Bars(Series(0, "2", labels))));
        var drawn = drawing.Labels.Single();
        var properties = drawn.Properties;

        await Assert.That(drawn.Text).IsEqualTo(text);
        await Assert.That($"{properties.FontFamily} {properties.FontSizePoints} {properties.ColorHex}{(properties.Bold ? " bold" : "")}").IsEqualTo(look);
        await Assert.That(string.Concat(new[] {fill, "DDEBF7"}.Where(_ => drawing.Filled(_).Count > 0))).IsEqualTo(filled);
        await Assert.That(drawn.Rotation).IsEqualTo(own.StartsWith("typed", StringComparison.Ordinal) && filled != fill ? -90 : 0);
    }

    [Test]
    [Arguments(12, 183.8, 6.0, 236.2, 23.6)]
    [Arguments(24, 160.7, 6.0, 259.3, 38.3)]
    public async Task ATitlesBox(int size, double left, double top, double right, double bottom)
    {
        var drawing = Titled(Title(size));

        await BoxIs(drawing, string.Create(CultureInfo.InvariantCulture, $"{left} {top} {right} {bottom}"));
        await Assert.That(drawing.Filled(fill).Single().X + drawing.Filled(fill).Single().Width / 2).IsEqualTo(drawing.Label("Title here").CentreX).Within(0.1f);
    }

    // The chart's edges hold a box dragged past them. A place outside the chart is not used, and without a mode it is
    // how far the box is moved
    [Test]
    [Arguments("0.3 0.4", true, "126.0 120.0 224.7 152.3")]
    [Arguments("0.9 0.4", true, "321.3 120.0 420.0 152.3")]
    [Arguments("0.9 0.9", true, "321.3 267.7 420.0 300.0")]
    [Arguments("0 0", true, "0.0 0.0 98.7 32.3")]
    [Arguments("-0.01 0.3", true, "160.7 6.0 259.3 38.3")]
    [Arguments("0.3 -0.1", true, "160.7 6.0 259.3 38.3")]
    [Arguments("1.2 0.3", true, "160.7 6.0 259.3 38.3")]
    [Arguments("0.2 0.3", false, "244.7 96.0 343.3 128.3")]
    [Arguments("-0.2 -0.3", false, "76.7 0.0 175.3 32.3")]
    public async Task ADraggedTitle(string at, bool edge, string box) =>
        await BoxIs(Titled(Title(layout: Layout(at, edge: edge))), box);

    // Turned, the box is the text's own and turns with it: PowerPoint's corners are (175.3,6.0) (260.8,55.3)
    // (244.6,83.3) (159.2,34.0)
    [Test]
    public async Task ATurnedTitlesBox()
    {
        var drawing = Titled(Title(body: "<a:bodyPr rot=\"1800000\" vert=\"horz\"/>"));
        var box = drawing.Filled(fill).Single();

        await Assert.That(box.Width).IsEqualTo(98.7f).Within(0.2f);
        await Assert.That(box.Height).IsEqualTo(32.3f).Within(0.2f);
        await Assert.That(box.X + box.Width / 2).IsEqualTo((175.3f + 244.6f) / 2).Within(0.2f);
        await Assert.That(box.Y + box.Height / 2).IsEqualTo((6 + 83.3f) / 2).Within(0.2f);
    }

    [Test]
    [Arguments(1, "t", 12, false, "179.4 6.0 240.6 26.5")]
    [Arguments(3, "b", 24, false, "26.3 259.0 393.7 294.0")]
    [Arguments(12, "t", 12, false, "38.7 6.0 381.3 45.5")]
    [Arguments(40, "b", 24, false, "38.7 85.5 381.3 294.0")]
    [Arguments(3, "l", 12, false, "6.0 119.2 63.0 180.8")]
    [Arguments(40, "r", 12, false, "350.9 16.7 414.0 283.3")]
    [Arguments(3, "tr", 24, false, "305.9 12.0 414.0 117.0")]
    [Arguments(3, "b", 12, true, "98.7 273.5 321.3 294.0")]
    [Arguments(12, "t", 12, true, "74.2 6.0 345.9 66.0")]
    [Arguments(12, "r", 24, true, "296.1 27.5 414.0 272.5")]
    public async Task ALegendsBox(int count, string position, int size, bool lines, string box) =>
        await BoxIs(Keyed(count, position, size, lines: lines), box);

    [Test]
    [Arguments(3, "b", "0.3 0.4", "", true, "126.0 120.0 309.7 140.5")]
    [Arguments(12, "b", "0.3 0.4", "", true, "77.3 120.0 420.0 159.5")]
    [Arguments(3, "r", "0.9 0.9", "", true, "363.0 238.5 420.0 300.0")]
    [Arguments(3, "b", "-0.1 0.3", "", true, "118.2 273.5 301.9 294.0")]
    [Arguments(3, "b", "0.3 0.4", "0.4 0.3", true, "126.8 120.0 294.8 210.0")]
    [Arguments(3, "b", "0.9 0.4", "0.4 0.3", true, "252.0 120.0 420.0 210.0")]
    [Arguments(3, "b", "1.2 0.4", "0.4 0.3", true, "118.2 273.5 301.9 294.0")]
    [Arguments(3, "b", "-0.2 -0.3", "0.4 0.3", false, "42.8 148.8 210.8 238.8")]
    public async Task ADraggedLegend(int count, string position, string at, string size, bool edge, string box) =>
        await BoxIs(Keyed(count, position, 12, Layout(at, size, edge)), box);

    // The entries of one held by the chart's edge go with it: PowerPoint has the first key 7.8pt inside the box
    [Test]
    public async Task ADraggedLegendsKeys_StayInItsBox()
    {
        var free = Keyed(3, "b", 12, Layout("0.3 0.4"));
        var held = Keyed(3, "b", 12, Layout("0.9 0.4"));

        static float Inside(ChartDrawing drawing) =>
            drawing.Filled("FF0000").Where(_ => _.Width < 7).Min(_ => _.X) - drawing.Filled(fill).Single().X;

        await Assert.That(Inside(held)).IsEqualTo(Inside(free)).Within(0.05f);
    }

    // The names of an axis and of its units
    [Test]
    public async Task AnAxissTitlesBox()
    {
        var units = $"<c:dispUnits><c:builtInUnit val=\"thousands\"/><c:dispUnitsLbl><c:layout/>{shape}</c:dispUnitsLbl></c:dispUnits>";
        var drawing = Draw(Space(Bars(Series(0, "20000 35000 12000")), CategoryAxis() + ValueAxis("", units), automaticLayout: true), 420, 300);
        var box = drawing.Filled(fill).Single();

        // Before it is turned up the axis, where PowerPoint's is 14.0 by 46.2
        await Assert.That(box.Width).IsEqualTo(46.2f).Within(0.2f);
        await Assert.That(box.Height).IsEqualTo(14).Within(0.2f);

        drawing = Draw(Space(Bars(Series(0, "1 2 3")), CategoryAxis(extra: Title(12)) + ValueAxis(), automaticLayout: true), 420, 300);
        await Assert.That(drawing.Filled(fill).Single().Y + drawing.Filled(fill).Single().Height).IsEqualTo(289).Within(0.2f);
    }

    // One moved from its usual place, as a plot is by a layout without modes: PowerPoint's plot is 42 to 210 across
    // and 15 to 105 down
    [Test]
    public async Task AMovedPlot()
    {
        var plot = $"<c:plotArea>{Layout("-0.2 -0.3", "0.4 0.3", edge: false).Replace("<c:manualLayout>", "<c:manualLayout><c:layoutTarget val=\"inner\"/>")}";
        var chart = Space(Bars(Series(0, "1 2 3")), automaticLayout: true).Replace("<c:plotArea>", plot).Replace("</c:plotArea>", shape + "</c:plotArea>");

        await BoxIs(Draw(chart, 420, 300), "42.0 15.0 210.0 105.0");
    }

    [Test]
    public async Task AScaledChartsBoxes_HaveScaledLines()
    {
        var labels = $"<c:dLbls>{shape}{flags}</c:dLbls>";
        var legend = $"<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/>{shape}</c:legend>";
        var chart = Space(Bars(Series(0, "1", labels)), chart: legend, automaticLayout: true).Replace("<c:autoTitleDeleted val=\"1\"/>", Title());
        var boxes = ChartDrawing.Of(Read(chart), 210, 150, 0.5).Filled(fill);

        await Assert.That(boxes.Count).IsEqualTo(3);
        await Assert.That(boxes.All(_ => _.Shape.LineWidthPoints == 0.5)).IsTrue();
    }

    // In HTML a turned label's box is turned as its text is
    [Test]
    public async Task InHtml()
    {
        const string space = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">";
        var title = Title(body: "<a:bodyPr rot=\"1800000\" vert=\"horz\"/>");
        var chart = Space(Bars(Series(0, "1")), automaticLayout: true).Replace("<c:autoTitleDeleted val=\"1\"/>", title);
        await Assert.That(chart).StartsWith(space);

        var html = DocumentConverter.ConvertToHtml(new MemoryStream(ChartPackage.Change("word/chart_anchored/input.docx", _ => chart)));
        var turns = Regex.Matches(html, "<g transform=\"(rotate\\(30 [^\"]*)\">(<svg[^>]*>.*?</svg>|<foreignObject)");

        await Assert.That(turns.Count).IsEqualTo(2);
        await Assert.That(turns[0].Groups[2].Value).Contains("#fff2cc");
        await Assert.That(turns[1].Groups[2].Value).IsEqualTo("<foreignObject");
    }
}
