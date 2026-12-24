/// <summary>
/// The titles of a chart's axes and the names of the units their labels are in: the room they take and where
/// they stand in it. The numbers are PowerPoint 16's (2026-12-24), of charts 400 by 300pt in Calibri at 9pt with
/// axis labels at 12.
/// </summary>
public class ChartAxisTitleTests
{
    const string axisText = "<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"1200\"/></a:pPr></a:p></c:txPr>";

    const string thousands = "<c:dispUnits><c:builtInUnit val=\"thousands\"/><c:dispUnitsLbl/></c:dispUnits>";

    static string Title(string text, int size, string body = "<a:bodyPr/>", string extra = "<c:overlay val=\"0\"/>") =>
        $"<c:title><c:tx><c:rich>{body}<a:p><a:pPr><a:defRPr sz=\"{size}00\" b=\"0\"/></a:pPr><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx>{extra}</c:title>";

    // Columns, or bars, of three values over a magenta plot, with what the axes hold besides
    static ChartDrawing Draw(string values, string category = "", string value = "", string direction = "col", string categoryScaling = "", string valueScaling = "", bool labels = true, string plotLabels = "")
    {
        var (across, up) = direction == "col" ? ("b", "l") : ("l", "b");
        var axes = ChartXml.CategoryAxis(categoryScaling, category + axisText, labels, across) +
                   ChartXml.ValueAxis(valueScaling, value + axisText, labels, position: up);
        if (categoryScaling.Length > 0)
        {
            axes = axes.Replace("<c:orientation val=\"minMax\"/>", "");
        }

        var plots = ChartXml.Bars(ChartXml.Series(0, values, plotLabels, categories: ChartXml.Categories(["C1", "C2", "C3"])), direction: direction);
        return ChartXml.Draw(
            ChartXml.Space(plots, axes, automaticLayout: true).Replace("</c:plotArea>", $"<c:spPr>{ChartXml.Solid("FF00FF")}</c:spPr></c:plotArea>"),
            400,
            300);
    }

    static async Task PlotIs(ChartDrawing drawing, double left, double top, double right, double bottom)
    {
        var plot = drawing.Filled("FF00FF").Single();

        await Assert.That(plot.X).IsEqualTo((float) left).Within(0.35f);
        await Assert.That(plot.Y).IsEqualTo((float) top).Within(0.35f);
        await Assert.That(plot.X + plot.Width).IsEqualTo((float) right).Within(0.35f);
        await Assert.That(plot.Y + plot.Height).IsEqualTo((float) bottom).Within(0.35f);
    }

    [Test]
    [Arguments(12, "col", 53.4, 12.3, 389, 247.6)]
    [Arguments(24, "col", 68.1, 12.3, 389, 232.9)]
    [Arguments(12, "bar", 53.8, 11, 382.9, 247.6)]
    [Arguments(24, "bar", 68.4, 11, 382.9, 232.9)]
    public async Task ATitle_TakesItsLineAndNinePoints(int size, string direction, double left, double top, double right, double bottom)
    {
        var drawing = Draw("20 30 10", Title("Names", size), Title("Values", size), direction);

        await PlotIs(drawing, left, top, right, bottom);

        // Each is in the middle of the plot, 12.4pt in from the chart's edge, and the upright axis's reads up it
        var (beside, under) = direction == "col" ? ("Values", "Names") : ("Names", "Values");
        var line = size * 1.2207f;
        await Assert.That(drawing.Label(beside).Rotation).IsEqualTo(-90);
        await Assert.That(drawing.Label(beside).CentreX).IsEqualTo(12.4f + line / 2).Within(0.1f);
        await Assert.That(drawing.Label(beside).CentreY).IsEqualTo((float) (top + bottom) / 2).Within(0.3f);
        await Assert.That(drawing.Label(under).Rotation).IsEqualTo(0);
        await Assert.That(drawing.Label(under).CentreX).IsEqualTo((float) (left + right) / 2).Within(0.3f);
        await Assert.That(drawing.Label(under).CentreY).IsEqualTo(300 - 12.4f - line / 2).Within(0.1f);
    }

    // It keeps the side its axis's labels would have, though those are at the other end or there are none
    [Test]
    public async Task ATitle_StaysWhereItsAxisWouldHaveIt()
    {
        var title = Title("Values", 18);

        await PlotIs(Draw("20 30 10", value: title, labels: false), 36, 11, 389, 289);

        var reversed = Draw("20 30 10", value: title, categoryScaling: "<c:orientation val=\"maxMin\"/>");
        await PlotIs(reversed, 11, 12.3, 339.2, 271.2);
        await Assert.That(reversed.Label("Values").CentreX).IsEqualTo(400 - 12.4f - 18 * 1.2207f / 2).Within(0.1f);

        await PlotIs(Draw("20 30 10", value: Title("Values", 18, extra: "")), 29.8, 12.3, 389, 271.2);
    }

    // Eight tenths of the chart along its axis and a fifth across, whichever way it reads
    [Test]
    [Arguments("A title for an axis that is a good deal", "<a:bodyPr/>", 2, -90)]
    [Arguments("A title for an axis that is a good", "<a:bodyPr rot=\"0\" vert=\"horz\"/>", 4, 0)]
    [Arguments("A title for an axis that is a good deal longer than the axis it is a title for", "<a:bodyPr/>", 3, -90)]
    public async Task ALongTitle_Wraps(string text, string body, int lines, double rotation)
    {
        var label = Draw("20 30 10", value: Title(text, 18, body)).Label(text);

        await Assert.That(label.Height).IsEqualTo(lines * 18 * 1.2207f).Within(0.1f);
        await Assert.That(label.Rotation).IsEqualTo(rotation);
    }

    // One as long as its axis and longer begins where the plot does
    [Test]
    public async Task ATitleLongerThanItsAxis_BeginsWithIt()
    {
        const string text = "A title for an axis that is a good deal longer";
        var drawing = Draw("20 30 10", Title(text, 18), Title(text, 18));
        var plot = drawing.Filled("FF00FF").Single();
        var under = drawing.Labels.Last(_ => _.Text == text);

        await Assert.That(under.X).IsEqualTo(plot.X + 2.9f).Within(0.3f);
    }

    [Test]
    [Arguments("<c:builtInUnit val=\"thousands\"/>", "20000 30000 10000", "35", "Thousands")]
    [Arguments("<c:builtInUnit val=\"hundreds\"/>", "20000 30000 10000", "350", "Hundreds")]
    [Arguments("<c:builtInUnit val=\"tenThousands\"/>", "20000 30000 10000", "3.5", "x 10000")]
    [Arguments("<c:builtInUnit val=\"millions\"/>", "2000000 3500000 1200000", "4", "Millions")]
    [Arguments("<c:custUnit val=\"500\"/>", "20000 30000 10000", "70", "x 500")]
    public async Task Units_DivideTheLabelsAndAreNamed(string unit, string values, string last, string name)
    {
        var drawing = Draw(values, value: $"<c:dispUnits>{unit}<c:dispUnitsLbl/></c:dispUnits>");

        await Assert.That(drawing.Texts).Contains(last);
        await Assert.That(drawing.Label(name).Properties.Bold).IsTrue();
        await Assert.That(Draw(values, value: $"<c:dispUnits>{unit}</c:dispUnits>").Texts).DoesNotContain(name);
    }

    // Against the labels, at the top of the axis
    [Test]
    public async Task TheNameOfTheUnits_StandsPastTheLabels()
    {
        var drawing = Draw("20000 35000 12000", value: thousands);
        var name = drawing.Label("Thousands");

        await PlotIs(drawing, 49.8, 12.3, 389, 271.2);
        await Assert.That(name.Rotation).IsEqualTo(-90);
        await Assert.That(name.CentreX).IsEqualTo(12.4f + 9 * 1.2207f / 2).Within(0.2f);
        await Assert.That(name.CentreY - name.Width / 2).IsEqualTo(12.3f + 2.9f).Within(0.4f);

        await PlotIs(Draw("20000 35000 12000", value: thousands, categoryScaling: "<c:orientation val=\"maxMin\"/>"), 11, 12.3, 350.2, 271.2);
        await PlotIs(Draw("20000 30000 10000", Title("Names", 18), Title("Values", 18) + thousands), 80.8, 12.3, 389, 240.3);
    }

    // In their units as the axis is: 20.5 thousand
    [Test]
    public async Task ADataLabel_IsInTheAxisUnits()
    {
        const string shown = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>";

        await Assert.That(Draw("20500 30000 10000", value: thousands, plotLabels: shown).Texts).Contains("20.5");
    }

    [Test]
    public async Task AScattersAxes_AreNamedToo()
    {
        var plots = ChartXml.Scatter(ChartXml.ScatterSeries(0, "1,20000 2,30000 3,10000"));
        var axes = ChartXml.ValueAxis("", Title("Across", 18) + axisText, true, "1", "b") + ChartXml.ValueAxis("", Title("Up", 18) + thousands + axisText, true);
        var drawing = ChartXml.Draw(ChartXml.Space(plots, axes.Replace("<c:crossAx val=\"1\"/>", "<c:crossAx val=\"3\"/>"), automaticLayout: true), 400, 300);

        await Assert.That(drawing.Label("Across").CentreY).IsEqualTo(300 - 12.4f - 18 * 1.2207f / 2).Within(0.1f);
        await Assert.That(drawing.Label("Up").CentreX).IsEqualTo(12.4f + 18 * 1.2207f / 2).Within(0.1f);
        await Assert.That(drawing.Label("Thousands").CentreX).IsGreaterThan(drawing.Label("Up").CentreX);
    }

    // With a sheet printed at half its size they shrink with the rest
    [Test]
    public async Task ASmallerSheet_HasSmallerTitles()
    {
        var chart = ChartXml.Read(ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2")), ChartXml.CategoryAxis(extra: Title("Names", 18)) + ChartXml.ValueAxis(), automaticLayout: true));
        var label = ChartDrawing.Of(chart, 200, 150, 0.5).Label("Names");

        await Assert.That(label.Properties.FontSizePoints).IsEqualTo(9);
        await Assert.That(label.CentreY).IsEqualTo((300 - 12.4f - 18 * 1.2207f / 2) / 2).Within(0.1f);
    }
}
