using static ChartXml;

/// <summary>
/// Where a chart's axes cross and where their labels stand. Every place here is read off the PDF PowerPoint 16
/// exported of the same chart (2026-12-24), 400 by 300pt with labels of 12pt Calibri: the ends of the category
/// axis and of the value axis, where the text of the first category's name starts, and where that of a 0 does.
/// </summary>
public class ChartAxisPlaceTests
{
    const string categoryLine = "808080";
    const string valueLine = "00B050";

    // An axis with so much said of it: "low", "high", "reversed", "min", "max" or the number it crosses at
    static string Axis(string element, int id, string said, string position, string scaling = "", string extra = "")
    {
        var words = said.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var place = words.FirstOrDefault(_ => _ is "low" or "high") ?? "nextTo";
        var crosses = words.FirstOrDefault(_ => _ is "min" or "max");
        var at = words.FirstOrDefault(_ => double.TryParse(_, out var _));
        var crossing = at == null ? $"<c:crosses val=\"{crosses ?? "autoZero"}\"/>" : $"<c:crossesAt val=\"{at}\"/>";
        return $"""
                <c:{element}>
                  <c:axId val="{id}"/>
                  <c:scaling>{scaling}<c:orientation val="{(words.Contains("reversed") ? "maxMin" : "minMax")}"/></c:scaling>
                  <c:delete val="0"/>
                  <c:axPos val="{position}"/>
                  <c:tickLblPos val="{place}"/>
                  <c:spPr><a:ln w="9525">{Solid(id == 1 ? categoryLine : valueLine)}</a:ln></c:spPr>
                  <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200"><a:latin typeface="Calibri"/></a:defRPr></a:pPr></a:p></c:txPr>
                  <c:crossAx val="{3 - id}"/>
                  {crossing}
                  {extra}
                </c:{element}>
                """;
    }

    static string Line(ChartDrawing drawing, string color)
    {
        var (from, to) = drawing.Strokes(color).Single();
        return $"{from.X} {from.Y} {to.X} {to.Y}";
    }

    // Where a label's text starts and its baseline, near enough: its box is 2pt wider than it, and either end or
    // both may have that. A name under its own length of axis is 13.3pt wide in the middle of it.
    static string Text(ChartDrawing drawing, string text)
    {
        var label = drawing.Label(text);
        return $"{(label.Width > 60 ? label.CentreX - 6.6 : label.X + 1)} {label.Y + 11.3}";
    }

    static async Task Near(string actual, string expected, double within)
    {
        var apart = actual.Split(' ').Zip(expected.Split(' '), (left, right) => Math.Abs(double.Parse(left) - double.Parse(right)));
        await Assert.That(apart.Max()).IsLessThan(within).Because($"{actual} is not {expected}");
    }

    [Test]
    // Beside an axis over values of both signs, and at either end of the plot
    [Arguments("col", "-20 30 10", "", "", "33.5 169.7 389 169.7", "33.5 12.3 33.5 287.7", "86.6 188.9", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "low", "", "33.5 160.3 389 160.3", "33.5 12.3 33.5 271.2", "86.6 290.6", "16.3 163.9")]
    [Arguments("col", "-20 30 10", "high", "", "33.5 176.7 389 176.7", "33.5 28.8 33.5 287.7", "86.6 16.6", "16.3 180.4")]
    [Arguments("col", "-20 -30 -10", "", "", "33.5 12.3 389 12.3", "33.5 12.3 33.5 287.7", "86.6 31.4", "16.3 15.8")]
    [Arguments("col", "20 30 10", "", "", "29.8 271.2 389 271.2", "29.8 12.3 29.8 271.2", "83.5 290.6", "12.6 275")]
    [Arguments("col", "-20 30 10", "", "high", "11 169.7 366.5 169.7", "11 12.3 11 287.7", "64.1 188.9", "377.9 173.3")]
    [Arguments("bar", "-20 30 10", "", "", "174.9 11 174.9 271.2", "18.9 271.2 382.9 271.2", "151.4 231.6", "172 290.6")]
    [Arguments("bar", "-20 30 10", "low", "", "181.3 11 181.3 271.2", "30.1 271.2 382.9 271.2", "6.5 231.6", "178.4 290.6")]
    [Arguments("bar", "-20 30 10", "high", "", "169.3 11 169.3 271.2", "18.9 271.2 369.9 271.2", "381.3 231.6", "166.4 290.6")]
    [Arguments("bar", "20 30 10", "high", "", "14 11 14 271.2", "14 271.2 369.9 271.2", "381.3 231.6", "11 290.6")]
    [Arguments("bar", "-20 30 10", "", "high", "174.9 28.8 174.9 289", "18.9 289 382.9 289", "151.4 249.4", "172 16.6")]
    // Where an axis crosses the other, or as near that as the other goes
    [Arguments("col", "-20 30 10", "min", "", "33.5 271.2 389 271.2", "33.5 12.3 33.5 271.2", "86.6 290.6", "16.3 163.9")]
    [Arguments("col", "-20 30 10", "max", "", "33.5 28.8 389 28.8", "33.5 28.8 33.5 287.7", "86.6 16.6", "16.3 180.4")]
    [Arguments("col", "-20 30 10", "-10", "", "33.5 209 389 209", "33.5 12.3 33.5 287.7", "86.6 228.3", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "20", "", "33.5 91 389 91", "33.5 12.3 33.5 287.7", "86.6 110.2", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "100", "", "33.5 12.3 389 12.3", "33.5 12.3 33.5 287.7", "86.6 31.4", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "", "max", "11 169.7 366.5 169.7", "366.5 12.3 366.5 287.7", "64.1 188.9", "377.9 173.3")]
    [Arguments("col", "-20 30 10", "", "1", "33.5 169.7 389 169.7", "33.5 12.3 33.5 287.7", "86.6 188.9", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "", "2", "11 169.7 389 169.7", "137 12.3 137 287.7", "67.8 188.9", "119.9 173.3")]
    [Arguments("col", "-20 30 10", "", "9", "11 169.7 389 169.7", "389 12.3 389 287.7", "67.8 188.9", "372.1 173.3")]
    [Arguments("bar", "-20 30 10", "max", "", "369.9 11 369.9 271.2", "18.9 271.2 369.9 271.2", "381.3 231.6", "166.4 290.6")]
    [Arguments("bar", "-20 30 10", "", "max", "174.9 28.8 174.9 289", "18.9 28.8 382.9 28.8", "151.4 249.4", "172 16.6")]
    [Arguments("bar", "-20 30 10", "", "2", "174.9 11 174.9 289", "18.9 196.3 382.9 196.3", "151.4 246.4", "172 215.7")]
    // An axis turned over takes the other to its far side, and its labels to that side of it
    [Arguments("col", "-20 30 10", "", "reversed", "33.5 130.3 389 130.3", "33.5 12.3 33.5 287.7", "86.6 118.3", "16.3 133.9")]
    [Arguments("col", "20 30 10", "", "reversed", "29.8 28.8 389 28.8", "29.8 28.8 29.8 287.7", "83.5 16.6", "12.6 32.2")]
    [Arguments("col", "-20 30 10", "reversed", "", "11 169.7 366.5 169.7", "366.5 12.3 366.5 287.7", "301.2 188.9", "377.9 173.3")]
    [Arguments("col", "20 30 10", "reversed", "reversed", "11 28.8 370.2 28.8", "370.2 28.8 370.2 287.7", "304.3 16.6", "381.6 32.2")]
    [Arguments("col", "-20 30 10", "reversed", "high", "33.5 169.7 389 169.7", "389 12.3 389 287.7", "323.7 188.9", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "reversed", "max", "33.5 169.7 389 169.7", "33.5 12.3 33.5 287.7", "323.7 188.9", "16.3 173.3")]
    [Arguments("col", "-20 30 10", "low", "reversed", "33.5 139.7 389 139.7", "33.5 28.8 33.5 287.7", "86.6 16.6", "16.3 143.3")]
    [Arguments("bar", "20 30 10", "", "reversed", "369.9 11 369.9 271.2", "17.1 271.2 369.9 271.2", "381.3 231.6", "367.1 290.6")]
    [Arguments("bar", "20 30 10", "reversed", "reversed", "369.9 28.8 369.9 289", "17.1 28.8 369.9 28.8", "381.3 75.7", "367.1 16.6")]
    public async Task AxesAndTheirLabels(string direction, string values, string category, string value, string categoryPlace, string valuePlace, string name, string zero)
    {
        var across = direction == "bar";
        var axes = Axis("catAx", 1, category, across ? "l" : "b") + Axis("valAx", 2, value, across ? "b" : "l");
        var drawing = Draw(Space(Bars(Series(0, values, categories: Categories(["C1", "C2", "C3"])), direction: direction), axes, automaticLayout: true), 400, 300);

        await Near(Line(drawing, categoryLine), categoryPlace, 0.5);
        await Near(Line(drawing, valueLine), valuePlace, 0.5);
        await Near(Text(drawing, "C1"), name, 1.6);
        await Near(Text(drawing, "0"), zero, 1.6);
    }

    // Columns and areas stand on the category axis where it crosses, not on 0, over an axis of -20 to 40
    [Test]
    [Arguments("", "20 30 10", "")]
    [Arguments("min", "40 50 30", "")]
    [Arguments("max", "", "20 10 30")]
    [Arguments("10", "10 20", "")]
    [Arguments("25", "5", "5 15")]
    public async Task ColumnsStandOnTheirAxis(string crossing, string above, string below)
    {
        var scaling = "<c:max val=\"40\"/><c:min val=\"-20\"/>";
        var axes = Axis("catAx", 1, crossing, "b") + Axis("valAx", 2, "", "l", scaling);
        var drawing = Draw(Space(Bars(Series(0, "20 30 10")), axes), 400, 600);
        var foot = drawing.Strokes(categoryLine).Single().From.Y;

        // 480pt for the 60 of them
        string Heights(bool standing) =>
            string.Join(' ', drawing.Filled(Colors[0]).Where(_ => _.Height > 1 && _.Y < foot - 1 == standing).Select(_ => $"{_.Height / 8:0}"));

        await Assert.That(Heights(true)).IsEqualTo(above);
        await Assert.That(Heights(false)).IsEqualTo(below);
    }

    [Test]
    public async Task AnAreaStandsOnItsAxis()
    {
        var axes = Axis("catAx", 1, "min", "b") + Axis("valAx", 2, "", "l", "<c:max val=\"40\"/><c:min val=\"-20\"/>");
        var area = Draw(Space(Areas(Series(0, "20 30 10")), axes), 400, 600).Filled(Colors[0]).Single();

        await Assert.That(area.Y + area.Height).IsEqualTo(540).Within(0.1f);
    }

    // On the ticks, an axis crosses at a category's own point
    [Test]
    [Arguments("1", 50f)]
    [Arguments("2", 150f)]
    [Arguments("3", 250f)]
    [Arguments("max", 350f)]
    public async Task AnAxisOnACategory(string crossing, float x)
    {
        var axes = Axis("catAx", 1, "", "b") + Axis("valAx", 2, crossing, "l", extra: "<c:crossBetween val=\"midCat\"/>");
        var drawing = Draw(Space(Lines(LineSeries(0, "1 2 3 4")), axes), 375, 300);

        await Assert.That(drawing.Strokes(valueLine).Single().From.X).IsEqualTo(37.5f + (x - 50)).Within(0.1f);
    }

    // A date is no place among the categories
    [Test]
    public async Task ADateToCrossAt_IsLeft()
    {
        var axes = Axis("dateAx", 1, "", "b") + Axis("valAx", 2, "45000", "l");

        await Assert.That(Draw(Space(Bars(Series(0, "1 2 3")), axes)).Strokes(valueLine).Single().From.X).IsEqualTo(50).Within(0.1f);
    }

    // Both of a scatter's axes: points at -20 to 30 across and -5 to 12 up, on -30 to 40 and -6 to 14
    [Test]
    [Arguments("", "", "18.9 205.1 382.9 205.1", "174.9 12.3 174.9 287.7", "11 224.4", "154.2 291.4")]
    [Arguments("max", "max", "18.9 28.8 370.2 28.8", "370.2 28.8 370.2 287.7", "11 16.6", "381.6 291.4")]
    [Arguments("5", "10", "18.9 136.2 382.9 136.2", "226.9 12.3 226.9 287.7", "11 155.5", "206.2 291.4")]
    [Arguments("reversed", "reversed", "17.1 94.9 381.1 94.9", "225.1 12.3 225.1 287.7", "373.4 82.9", "236.4 15.8")]
    public async Task AScatter(string across, string up, string level, string upright, string first, string foot)
    {
        var axes = Axis("valAx", 1, across, "b") + Axis("valAx", 2, up, "l");
        var drawing = Draw(Space(Scatter(ScatterSeries(0, "-20,-5 30,12 10,8")), axes, automaticLayout: true), 400, 300);

        await Near(Line(drawing, categoryLine), level, 0.5);
        await Near(Line(drawing, valueLine), upright, 0.5);
        await Near(Text(drawing, "-30"), first, 1.6);
        await Near(Text(drawing, "-6"), foot, 1.6);
    }

    // A second value axis at the same end stands a point and a half past the first one's labels, 24.8pt out for
    // labels of two figures
    [Test]
    [Arguments("", "35.9 60.7")]
    [Arguments("min", "35.9 60.7")]
    [Arguments("max", "29.8 364.1")]
    public async Task ASecondValueAxis(string crossing, string places)
    {
        var second = Axis("valAx", 2, crossing, "r").Replace("<c:axId val=\"2\"/>", "<c:axId val=\"4\"/>").Replace("<c:crossAx val=\"1\"/>", "<c:crossAx val=\"3\"/>");
        var axes = Axis("catAx", 1, "", "b") + Axis("valAx", 2, "", "l") +
                   Axis("catAx", 1, "", "b").Replace("<c:axId val=\"1\"/>", "<c:axId val=\"3\"/>").Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>").Replace("<c:crossAx val=\"2\"/>", "<c:crossAx val=\"4\"/>") + second;
        var plots = Bars(Series(0, "20 30 10")) + Lines(LineSeries(1, "100 200 150")).Replace("<c:axId val=\"1\"/>", "<c:axId val=\"3\"/>").Replace("<c:axId val=\"2\"/>", "<c:axId val=\"4\"/>");
        var drawing = Draw(Space(plots, axes, automaticLayout: true), 400, 300);

        await Near(string.Join(' ', drawing.Strokes(valueLine).Select(_ => _.From.X).Order()), places, 0.5);
    }

    // Names turned over an axis run up from it, where those under it run up to it
    [Test]
    public async Task TurnedNamesOverAnAxis()
    {
        var names = Categories(Enumerable.Range(0, 12).Select(_ => $"Telecommunications {_}"));
        ChartDrawing Drawn(string said) =>
            Draw(Space(Bars(Series(0, "20 30 10 20 30 10 20 30 10 20 30 10", categories: names)), Axis("catAx", 1, said, "b") + Axis("valAx", 2, "", "l"), automaticLayout: true), 400, 300);

        var under = Drawn("low");
        var over = Drawn("high");
        var line = over.Strokes(valueLine).Single();
        var label = over.Label("Telecommunications 0");

        await Assert.That(label.Rotation).IsEqualTo(-45);
        await Assert.That(under.Label("Telecommunications 0").Rotation).IsEqualTo(-45);
        await Assert.That(line.From.Y).IsEqualTo(106.7f).Within(1);
        await Assert.That(line.From.X).IsEqualTo(under.Strokes(valueLine).Single().From.X).Within(0.1f);
        await Assert.That(label.X + label.Width / 2).IsGreaterThan(line.From.X + 40);
        await Assert.That(label.Y + label.Height / 2).IsLessThan(line.From.Y - 40);
    }
}
