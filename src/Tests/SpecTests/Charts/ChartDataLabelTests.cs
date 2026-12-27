using static ChartXml;

/// <summary>
/// Which points of a chart are labelled, what their labels say and where they stand, as PowerPoint 16 draws
/// them. The value axis runs 0 to 4 over the plot from y 450 up to 50, a unit to 100pt.
/// </summary>
public class ChartDataLabelTests
{
    const string points = "1 2 3";

    static readonly string names = Categories(["A", "B", "C"]);

    static string Flag(string name, bool on) => $"<c:{name} val=\"{(on ? 1 : 0)}\"/>";

    static string Shows(string parts) =>
        Flag("showLegendKey", false) +
        Flag("showVal", parts.Contains('v')) +
        Flag("showCatName", parts.Contains('c')) +
        Flag("showSerName", parts.Contains('s')) +
        Flag("showPercent", parts.Contains('p')) +
        Flag("showBubbleSize", parts.Contains('b'));

    // One point's label: what stands before its flags, and the parts it shows
    static string One(int index, string parts, string before = "") =>
        $"<c:dLbl><c:idx val=\"{index}\"/>{before}{Shows(parts)}</c:dLbl>";

    static string Labels(string parts, string own = "", string before = "") =>
        $"<c:dLbls>{own}{before}{Shows(parts)}</c:dLbls>";

    static string Position(string place) => $"<c:dLblPos val=\"{place}\"/>";

    static string Format(string code) => $"<c:numFmt formatCode=\"{code}\" sourceLinked=\"0\"/>";

    static string Style(int size, string color) =>
        $"<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"{size}\" b=\"1\">{Solid(color)}</a:defRPr></a:pPr></a:p></c:txPr>";

    static string Rich(string paragraphs) => $"<c:tx><c:rich><a:bodyPr/>{paragraphs}</c:rich></c:tx>";

    static ChartDrawing Columns(string labels, string values = points) =>
        Draw(Space(Bars(Series(0, values, labels, categories: names))));

    static string Texts(ChartDrawing drawing) => string.Join(" | ", drawing.Texts);

    [Test]
    [Arguments("bar")]
    [Arguments("line")]
    [Arguments("area")]
    [Arguments("pie")]
    [Arguments("bar3D")]
    [Arguments("line3D")]
    public async Task OnePoint_LabelsNoOther(string kind)
    {
        var labels = Labels("", One(1, "v"));
        var plot = kind switch
        {
            "bar" => Bars(Series(0, points, labels)),
            "bar3D" => Bars(Series(0, points, labels)).Replace("barChart", "bar3DChart"),
            "line" => Lines(LineSeries(0, points, labels)),
            "line3D" => Lines(Series(0, points, labels)).Replace("lineChart", "line3DChart"),
            "area" => Areas(Series(0, points, labels)),
            _ => Pie(Series(0, points, labels))
        };

        await Assert.That(Texts(Draw(Space(plot, kind == "pie" ? "" : null)))).IsEqualTo("2");
    }

    [Test]
    public async Task APointWithNothingToShow_IsNotLabelled() =>
        await Assert.That(Texts(Columns(Labels("v", One(1, ""))))).IsEqualTo("1 | 3");

    [Test]
    public async Task ADeletedLabel() =>
        await Assert.That(Texts(Columns(Labels("v", "<c:dLbl><c:idx val=\"1\"/><c:delete val=\"1\"/></c:dLbl>")))).IsEqualTo("1 | 3");

    [Test]
    public async Task DeletedLabels() =>
        await Assert.That(Texts(Columns("<c:dLbls><c:delete val=\"1\"/></c:dLbls>"))).IsEqualTo("");

    [Test]
    [Arguments("v", "2")]
    [Arguments("c", "B")]
    [Arguments("s", "S0")]
    [Arguments("cv", "B, 2")]
    [Arguments("scv", "S0, B, 2")]
    [Arguments("vp", "2")]
    public async Task WhatALabelSays(string parts, string text)
    {
        await Assert.That(Columns(Labels(parts)).Texts.ElementAt(1)).IsEqualTo(text);
        await Assert.That(Texts(Columns(Labels("", One(1, parts))))).IsEqualTo(text);
    }

    // What a label leaves unsaid it shows, and a pie's share of the whole with it
    [Test]
    public async Task FlagsLeftOut()
    {
        await Assert.That(Columns("<c:dLbls/>").Texts.ElementAt(1)).IsEqualTo("S0, B, 2");
        await Assert.That(Columns("<c:dLbls><c:showSerName val=\"0\"/></c:dLbls>").Texts.ElementAt(1)).IsEqualTo("B, 2");
        await Assert.That(Texts(Columns(Labels("", "<c:dLbl><c:idx val=\"1\"/></c:dLbl>")))).IsEqualTo("S0, B, 2");
        await Assert.That(Draw(Space(Pie(Series(0, "1 1 2", "<c:dLbls/>", categories: names)), "")).Texts.Last()).IsEqualTo("S0, C, 2, 50%");
    }

    [Test]
    public async Task ASeparator()
    {
        await Assert.That(Columns(Labels("cv").Replace("</c:dLbls>", "<c:separator>; </c:separator></c:dLbls>")).Texts.First()).IsEqualTo("A; 1");
        await Assert.That(Columns(Labels("cv").Replace("</c:dLbls>", "<c:separator>\n</c:separator></c:dLbls>")).Texts.First()).IsEqualTo("A\n1");
        await Assert.That(Texts(Columns(Labels("", One(1, "cv").Replace("</c:dLbl>", "<c:separator> / </c:separator></c:dLbl>"))))).IsEqualTo("B / 2");
    }

    // PowerPoint sets a pie's category over its percent, unless a label of its own says otherwise
    [Test]
    public async Task APiesCategoryAndPercent()
    {
        var pie = Draw(Space(Pie(Series(0, "1 1 2", Labels("cp", One(1, "cp")), categories: names)), ""));

        await Assert.That(Texts(pie)).IsEqualTo("A\n25% | B, 25% | C\n50%");
    }

    // Told to show the size of a bubble, a chart that has none sets its labels out as if there were something more in
    // them: a pie's on one line, and an area's name at each of its points and not once in its middle
    [Test]
    public async Task ASize_WhereThereIsNone()
    {
        await Assert.That(Texts(Draw(Space(Pie(Series(0, "1 1 2", Labels("cpb"), categories: names)), "")))).IsEqualTo("A, 25% | B, 25% | C, 50%");
        await Assert.That(Texts(Draw(Space(Areas(Series(0, points, Labels("s"))))))).IsEqualTo("S0");
        await Assert.That(Texts(Draw(Space(Areas(Series(0, points, Labels("sb"))))))).IsEqualTo("S0 | S0 | S0");
        await Assert.That(Columns(Labels("b")).Texts).IsEmpty();
    }

    [Test]
    public async Task AScattersCategory_IsItsX()
    {
        var series = ScatterSeries(0, "1.5,1 2,3").Replace("<c:xVal>", Labels("cv") + "<c:xVal>");
        var drawing = Draw(Space(Scatter(series), ValueAxis(id: "1", position: "b") + ValueAxis()));

        await Assert.That(Texts(drawing)).IsEqualTo("1.5, 1 | 2, 3");
    }

    // A point's label takes the series' format and look, and its own over them
    [Test]
    public async Task FormatAndLook()
    {
        var drawing = Columns(Labels("v", One(0, "v") + One(1, "v", Format("0.0") + Style(1800, "123456")), Format("0.00") + Style(1200, "654321")));

        await Assert.That(Texts(drawing)).IsEqualTo("1.00 | 2.0 | 3.00");
        await Assert.That(string.Join(' ', drawing.Labels.Select(_ => $"{_.Properties.FontSizePoints}/{_.Properties.ColorHex}"))).IsEqualTo("12/654321 18/123456 12/654321");
    }

    [Test]
    public async Task ALabelInASmallerSheet_ShrinksWithIt()
    {
        var chart = Read(Space(Bars(Series(0, points, Labels("", One(1, "v", Style(1800, "123456")))))));
        var label = ChartDrawing.Of(chart, 500, 500, 0.5).Labels.Single();

        await Assert.That(label.Properties.FontSizePoints).IsEqualTo(9);
    }

    [Test]
    public async Task TypedText()
    {
        var text = Rich("<a:p><a:r><a:t>custom </a:t></a:r><a:r><a:t>text</a:t></a:r></a:p><a:p><a:r><a:t>here</a:t></a:r></a:p>");

        await Assert.That(Texts(Columns(Labels("", One(1, "v", text))))).IsEqualTo("custom text\nhere");
    }

    // PowerPoint writes a field's text as a name in brackets
    [Test]
    public async Task Fields()
    {
        static string Field(string type) => $"<a:fld id=\"{{0}}\" type=\"{type}\"><a:t>[{type}]</a:t></a:fld>";

        var text = Rich($"<a:p>{Field("SERIESNAME")}<a:r><a:t> - </a:t></a:r>{Field("CATEGORYNAME")}<a:r><a:t>: </a:t></a:r>{Field("VALUE")}<a:r><a:t> units</a:t></a:r></a:p>");
        await Assert.That(Texts(Columns(Labels("v", One(1, "v", text), Format("0.0"))))).IsEqualTo("1.0 | S0 - B: 2.0 units | 3.0");

        var pie = Pie(Series(0, "1 3", Labels("", One(1, "v", Rich($"<a:p>{Field("PERCENTAGE")}</a:p>")))));
        await Assert.That(Texts(Draw(Space(pie, "")))).IsEqualTo("75%");
    }

    // Excel's labels taken from cells: the cells' text is in the series, by point
    [Test]
    [Arguments(true, "from a cell")]
    [Arguments(false, "2")]
    public async Task ACellRangesField(bool cached, string text)
    {
        const string c15 = "xmlns:c15=\"http://schemas.microsoft.com/office/drawing/2012/chart\"";
        var range = $"<c:extLst><c:ext uri=\"{{02D57815-91ED-43cb-92C2-25804820EDAC}}\" {c15}><c15:datalabelsRange><c15:f>S!A1:A3</c15:f><c15:dlblRangeCache><c:ptCount val=\"3\"/><c:pt idx=\"1\"><c:v>from a cell</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst>";
        var label = One(1, "v", Rich("<a:p><a:fld id=\"{0}\" type=\"CELLRANGE\"><a:t>[CELLRANGE]</a:t></a:fld></a:p>"));
        var drawing = Draw(Space(Bars(Series(0, points, Labels("", label), after: cached ? range : ""))));

        await Assert.That(Texts(drawing)).IsEqualTo(text);
    }

    // The middle bar is 2 high, 250 to 450. A label's text is 3pt from what it stands against and 1.5 more, in its box.
    [Test]
    [Arguments("outEnd", 234.5f)]
    [Arguments("inEnd", 254.5f)]
    [Arguments("ctr", 344.5f)]
    [Arguments("inBase", 434.5f)]
    public async Task AColumnsLabel(string place, float top)
    {
        foreach (var drawing in new[] {Columns(Labels("", One(1, "v", Position(place)))), Columns(Labels("v", before: Position(place)))})
        {
            var label = drawing.Label("2");

            await Assert.That(label.CentreX).IsEqualTo(250).Within(0.1f);
            await Assert.That(label.Y).IsEqualTo(top).Within(0.1f);
            await Assert.That(label.Height).IsEqualTo(11).Within(0.1f);
        }
    }

    // A point's label does not take its series' place, but its kind's own
    [Test]
    public async Task APlace_IsNotHandedDown()
    {
        var drawing = Columns(Labels("v", One(1, "v"), Position("ctr")));

        await Assert.That(drawing.Label("1").CentreY).IsEqualTo(400).Within(1f);
        await Assert.That(drawing.Label("2").Y).IsLessThan(250);
    }

    // -2 hangs from the axis at y 250 to 450, on -4 to 4
    [Test]
    [Arguments("", 354.5f)]
    [Arguments("outEnd", 354.5f)]
    [Arguments("inEnd", 334.5f)]
    [Arguments("ctr", 294.5f)]
    [Arguments("inBase", 254.5f)]
    public async Task ANegativeColumnsLabel(string place, float top)
    {
        var labels = Labels("v", before: place == "" ? "" : Position(place));
        var label = Draw(Space(Bars(Series(0, "-2", labels)), CategoryAxis() + ValueAxis("<c:max val=\"4\"/><c:min val=\"-4\"/>"))).Labels.Single();

        await Assert.That(label.Y).IsEqualTo(top).Within(0.1f);
    }

    // 2 runs from the axis at x 250 to 350, and -2 back to 150. The text is 6pt off, half in its box and half out.
    [Test]
    [Arguments("2", "", 356, null)]
    [Arguments("2", "inEnd", null, 344)]
    [Arguments("2", "inBase", 256, null)]
    [Arguments("-2", "", null, 144)]
    [Arguments("-2", "inEnd", 156, null)]
    [Arguments("-2", "inBase", null, 244)]
    public async Task ABarsLabel(string value, string place, float? left, float? right)
    {
        var label = Bar(value, place);

        await Assert.That(left is { } start ? label.X - start : label.X + label.Width - right!.Value).IsEqualTo(0).Within(0.1f);
        await Assert.That(label.CentreY).IsEqualTo(250).Within(0.1f);
    }

    [Test]
    [Arguments("2", 300)]
    [Arguments("-2", 200)]
    public async Task ABarsLabel_InItsMiddle(string value, float middle) =>
        await Assert.That(Bar(value, "ctr").CentreX).IsEqualTo(middle).Within(0.1f);

    static ChartLabel Bar(string value, string place)
    {
        var labels = Labels("v", before: place == "" ? "" : Position(place));
        var axes = CategoryAxis(position: "l") + ValueAxis("<c:max val=\"4\"/><c:min val=\"-4\"/>", position: "b");
        return Draw(Space(Bars(Series(0, value, labels), direction: "bar"), axes)).Labels.Single();
    }

    [Test]
    public async Task AStackedColumnsLabel_IsInItsMiddle()
    {
        var drawing = Draw(Space(Bars(Series(0, "1", Labels("v")) + Series(1, "2", Labels("v")), "stacked")));

        await Assert.That(drawing.Label("1").CentreY).IsEqualTo(400).Within(0.1f);
        await Assert.That(drawing.Label("2").CentreY).IsEqualTo(250).Within(0.1f);
    }

    // A label dragged from its place carries how far, as a part of the chart
    [Test]
    [Arguments("bar")]
    [Arguments("line")]
    public async Task AMovedLabel(string kind)
    {
        const string moved = "<c:layout><c:manualLayout><c:x val=\"0.1\"/><c:y val=\"-0.05\"/></c:manualLayout></c:layout>";
        ChartLabel Label(string before)
        {
            var labels = Labels("", One(1, "v", before));
            return Draw(Space(kind == "bar" ? Bars(Series(0, points, labels)) : Lines(LineSeries(0, points, labels)))).Labels.Single();
        }

        var still = Label("");
        var label = Label(moved);

        await Assert.That(label.X - still.X).IsEqualTo(50).Within(0.1f);
        await Assert.That(label.Y - still.Y).IsEqualTo(-25).Within(0.1f);
    }

    // chart_anchored's bars, given their quarters over their values
    [Test]
    public async Task TwoLines_InHtml()
    {
        var bytes = ChartPackage.Change(
            "word/chart_anchored/input.docx",
            _ => _.Replace("<c:showCatName val=\"0\"/>", "<c:showCatName val=\"1\"/>").Replace("</c:dLbls>", "<c:separator>\n</c:separator></c:dLbls>"));
        var html = DocumentConverter.ConvertToHtml(new MemoryStream(bytes));

        await Assert.That(Regex.IsMatch(html, "white-space: pre; text-align: center;[^>]*>Q1\n42</div>")).IsTrue();
    }
}
