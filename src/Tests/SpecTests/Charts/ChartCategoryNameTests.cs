using static ChartXml;

/// <summary>
/// Which categories a chart has: as many as its longest series has values, whatever their names. What is expected is
/// what PowerPoint 16 drew of the same charts (2026-12-27, 80 charts).
/// </summary>
public class ChartCategoryNameTests
{
    static readonly string axes = CategoryAxis(labels: true) + ValueAxis();

    static string Names(int count) =>
        count == 0 ? "" : Categories(Enumerable.Range(1, count).Select(_ => $"C{_}"));

    static string Column(int index, string values, int names) =>
        Series(index, values, categories: Names(names));

    static string Line(int index, string values, int names) =>
        LineSeries(index, values, categories: Names(names));

    static string Texts(string plots, string? drawn = null) =>
        string.Join(' ', Draw(Space(plots, drawn ?? axes)).Texts);

    // Names past the last value are not drawn, and the bars share the whole of the axis
    [Test]
    [Arguments("1 2 3", "", "C1 C2 C3", 400 / 3d)]
    [Arguments("1 2 3", "3 1 2 4 2", "C1 C2 C3 C4 C5", 40)]
    // The last of its values being blank, it has it still
    [Arguments("1 2 -", "", "C1 C2 C3", 400 / 3d)]
    public async Task OfBars(string first, string second, string expected, double width)
    {
        var drawing = Draw(Space(Bars(Column(0, first, 6) + (second == "" ? "" : Column(1, second, 6))), axes));

        await Assert.That(string.Join(' ', drawing.Texts)).IsEqualTo(expected);
        await Assert.That((double) drawing.Filled(Colors[0])[0].Width).IsEqualTo(width).Within(0.1);
    }

    [Test]
    [Arguments("across")]
    [Arguments("stacked")]
    [Arguments("line")]
    [Arguments("area")]
    [Arguments("on ticks")]
    [Arguments("stock")]
    [Arguments("radar")]
    [Arguments("depth")]
    public async Task OfEveryKind(string kind)
    {
        var plot = kind switch
        {
            "across" => Bars(Column(0, "1 2 3", 6), direction: "bar"),
            "stacked" => Bars(Column(0, "1 2 3", 6) + Column(1, "1 2 1", 6), "stacked"),
            "area" => Areas(Column(0, "1 2 3", 6)),
            "stock" => $"<c:stockChart>{Line(0, "3 4 3", 6)}{Line(1, "1 2 1", 6)}{Line(2, "2 3 2", 6)}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:stockChart>",
            "radar" => $"<c:radarChart><c:radarStyle val=\"marker\"/>{Line(0, "1 2 3", 6)}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>",
            "depth" => Bars(Column(0, "1 2 3", 6)).Replace("barChart", "bar3DChart"),
            _ => Lines(Line(0, "1 2 3", 6))
        };
        var drawn = CategoryAxis(labels: true) + ValueAxis(extra: kind == "on ticks" ? "<c:crossBetween val=\"midCat\"/>" : "");
        await Assert.That(Texts(plot, drawn).Split(' ')).IsEquivalentTo(["C1", "C2", "C3"]);
    }

    // Fewer names than values leave the last ones without
    [Test]
    public async Task FewerNamesThanValues()
    {
        var drawing = Draw(Space(Bars(Column(0, "3 1 2 4 2", 3)), axes));

        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => _ != ""))).IsEqualTo("C1 C2 C3");
        await Assert.That(drawing.Filled(Colors[0]).Count).IsEqualTo(5);
    }

    // One with nothing to draw still says what it would be of
    [Test]
    public async Task WithNoValues_TheNamesAreKept() =>
        await Assert.That(Texts(Bars(Column(0, "", 6)))).IsEqualTo("C1 C2 C3 C4 C5 C6");

    [Test]
    public async Task WithNoNames_TheyAreNumbered() =>
        await Assert.That(Texts(Bars(Column(0, "3 1 2 4 2", 0)))).IsEqualTo("1 2 3 4 5");

    // As the labels of its points are
    [Test]
    public async Task WithNoNames_TheirLabelsAreNumbered()
    {
        const string labels = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"1\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";
        await Assert.That(Texts(Bars(Series(0, "3 1", labels)), CategoryAxis() + ValueAxis())).IsEqualTo("1 2");
    }

    // A chart of several plots has the values and the names of them all: one with no names, those of the first with any
    [Test]
    [Arguments("1 2 3", 6, "3 1 2 4 2", 6, "C1 C2 C3 C4 C5")]
    [Arguments("1 2 3", 0, "3 1 2", 3, "C1 C2 C3")]
    [Arguments("1 2 3", 3, "3 1 2", 0, "C1 C2 C3")]
    [Arguments("1 2 3", 0, "3 1 2", 0, "1 2 3")]
    public async Task OfACombination(string bars, int barNames, string line, int lineNames, string expected) =>
        await Assert.That(Texts(Bars(Column(0, bars, barNames)) + Lines(Line(1, line, lineNames)))).IsEqualTo(expected);

    // Four quarters, and the years over them: the category each starts at and its name
    static string Quarters(params (int Start, string Name)[] years)
    {
        static string Level(IEnumerable<(int Start, string Name)> names) =>
            $"<c:lvl>{string.Concat(names.Select(_ => $"<c:pt idx=\"{_.Start}\"><c:v>{_.Name}</c:v></c:pt>"))}</c:lvl>";

        var quarters = Level(Enumerable.Range(0, 4).Select(_ => (_, $"Q{_ + 1}")));
        return $"<c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val=\"6\"/>{quarters}{Level(years)}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>";
    }

    static readonly string grouped = CategoryAxis(labels: true, extra: "<c:noMultiLvlLbl val=\"0\"/>") + ValueAxis();

    [Test]
    public async Task OfTheOuterLevels() =>
        await Assert.That(Texts(Bars(Series(0, "1 2 3", categories: Quarters((0, "Y1"), (3, "Y2")))), grouped).Split(' ')).IsEquivalentTo(["Q1", "Q2", "Q3", "Y1"]);

    // An outer level whose names are all past the last value takes no line under the others
    [Test]
    public async Task AnOuterLevelPastTheValues_TakesNoLine()
    {
        float Foot(params (int Start, string Name)[] years) =>
            Draw(Space(Bars(Series(0, "4 4 4", categories: Quarters(years))), grouped, automaticLayout: true)).Filled(Colors[0]).Max(_ => _.Y + _.Height);

        await Assert.That(Foot((3, "Y2"))).IsEqualTo(Foot());
        await Assert.That(Foot((0, "Y1"))).IsLessThan(Foot() - 10);
    }

    // Names that are all empty take no line, but the gap between them and the axis stays
    [Test]
    [Arguments("col")]
    [Arguments("bar")]
    [Arguments("depth")]
    public async Task EmptyNames_TakeNoLine(string direction)
    {
        const string size = "<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"2400\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:pPr></a:p></c:txPr>";

        // The room under or beside the bars
        double Taken(string name, bool shown = true)
        {
            var bars = Bars(Series(0, "4 4", categories: Categories([name, name])), direction: direction == "bar" ? "bar" : "col");
            var space = Space(
                direction == "depth" ? bars.Replace("barChart", "bar3DChart") : bars,
                CategoryAxis(labels: shown, extra: size) + ValueAxis(),
                view: direction == "depth" ? "<c:view3D><c:rotX val=\"0\"/><c:rotY val=\"0\"/><c:rAngAx val=\"1\"/></c:view3D>" : "",
                automaticLayout: true);
            var faces = Draw(space).Faces(Colors[0]);
            return direction == "bar" ? faces.Min(_ => _.X) : 500 - faces.Max(_ => _.Y + _.Height);
        }

        // A line of 24pt Calibri, or how wide its letter is, is what the names take over the empty ones
        await Assert.That(Taken("H") - Taken("")).IsEqualTo(direction == "bar" ? 14.95 : 29.3).Within(0.1);
        await Assert.That(Taken("")).IsGreaterThan(Taken("", false) + 2);
    }
}
