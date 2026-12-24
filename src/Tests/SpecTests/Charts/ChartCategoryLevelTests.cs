using static ChartXml;

/// <summary>
/// Categories of several levels (<c>c:multiLvlStrRef</c>). Every expected place is read off PowerPoint 16's PDF of
/// the same chart (2026-12-25): 420 by 300pt, eight quarters over two years, in Calibri at 12pt.
/// </summary>
public class ChartCategoryLevelTests
{
    const string axisColor = "808080";
    const string years = "2024 - - - 2025";
    const string tiered = "<c:noMultiLvlLbl val=\"0\"/>";

    static string Level(string names) =>
        $"<c:lvl>{string.Concat(names.Split(' ').Index().Where(_ => _.Item != "-").Select(_ => $"<c:pt idx=\"{_.Index}\"><c:v>{_.Item.Replace('_', ' ')}</c:v></c:pt>"))}</c:lvl>";

    // The quarters, and over them the levels given: names parted by spaces, a category without one by "-"
    static string Levels(params string[] outer) =>
        $"<c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val=\"8\"/>{Level("Q1 Q2 Q3 Q4 Q1 Q2 Q3 Q4")}{string.Concat(outer.Select(Level))}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>";

    static string Text(string body) =>
        $"<c:txPr>{body}<a:p><a:pPr><a:defRPr sz=\"1200\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:pPr></a:p></c:txPr>";

    static string Axes(bool across = false, string axis = tiered, string order = "minMax", string place = "nextTo", string line = $"<a:solidFill><a:srgbClr val=\"{axisColor}\"/></a:solidFill>", string body = "<a:bodyPr/>") =>
        CategoryAxis(extra: $"<c:spPr><a:ln w=\"9525\">{line}</a:ln></c:spPr>{Text(body)}{axis}", labels: true, position: across ? "l" : "b").Replace("minMax", order).Replace("nextTo", place) +
        ValueAxis("", labels: true, position: across ? "b" : "l");

    static ChartDrawing Columns(string categories, string? axes = null, string values = "20 35 12 28 31 9 24 15") =>
        Draw(Space(ChartXml.Bars(Series(0, values, categories: categories)), axes ?? Axes(), automaticLayout: true), 420, 300);

    static ChartDrawing Across(string categories, string? axes = null) =>
        Draw(Space(ChartXml.Bars(Series(0, "20 35 12 28 31 9 24 15", categories: categories), direction: "bar"), axes ?? Axes(across: true), automaticLayout: true), 420, 300);

    // The lines between groups: where each stands along the axis, for every stretch away from it
    static string Lines(ChartDrawing drawing, bool across = false)
    {
        var lines = drawing
            .Strokes(axisColor)
            .Select(_ => across ? (At: _.From.Y, From: _.From.X, To: _.To.X) : (At: _.From.X, From: _.From.Y, To: _.To.Y))
            .Where(_ => Math.Abs(_.From - _.To) is > 0.1f and < 120)
            .GroupBy(_ => (Math.Round(Math.Min(_.From, _.To)), Math.Round(Math.Max(_.From, _.To))))
            .OrderBy(_ => _.Key);
        return string.Join(", ", lines.Select(_ => $"{_.Key.Item1}-{_.Key.Item2}: {string.Join(' ', _.Select(line => Math.Round(line.At)).Order())}"));
    }

    static async Task IsAt(ChartLabel label, double x, double y)
    {
        await Assert.That(label.CentreX).IsEqualTo((float) x).Within(0.6f);
        await Assert.That(label.CentreY).IsEqualTo((float) y).Within(0.6f);
    }

    [Test]
    public async Task UnderColumns()
    {
        var drawing = Columns(Levels(years));

        await Assert.That(Lines(drawing)).IsEqualTo("249-272: 24 216 409, 272-295: 24 216 409");
        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => _[0] == 'Q'))).IsEqualTo("Q1 Q2 Q3 Q4 Q1 Q2 Q3 Q4");
        await IsAt(drawing.Label("2024"), 120.1, 287.4);
        await IsAt(drawing.Label("2025"), 312.7, 287.4);
    }

    // Read up the chart, with the first line outmost
    [Test]
    public async Task BesideBars()
    {
        var drawing = Across(Levels(years));

        await Assert.That(Lines(drawing, across: true)).IsEqualTo("5-32: 11 144 277, 32-58: 11 144 277");
        await IsAt(drawing.Label("2024"), 13.1, 210.4);
        await IsAt(drawing.Label("2025"), 13.1, 77.5);
        await Assert.That(drawing.Label("2024").Rotation).IsEqualTo(-90);
        await Assert.That(drawing.Labels.Where(_ => _.Text[0] == 'Q').All(_ => _.Rotation == 0)).IsTrue();
    }

    // The innermost names are parted where the next level is, and each level after it where it is itself
    [Test]
    public async Task ThreeLevels()
    {
        var drawing = Columns(Levels("A - B - C - D -", years, "North"));

        await Assert.That(Lines(drawing)).IsEqualTo("203-226: 24 120 216 313 409, 226-249: 24 120 216 313 409, 249-272: 24 216 409, 272-295: 24 409");
        await IsAt(drawing.Label("North"), 216.4, 287.4);
    }

    // What is before the first name of a level has none, and an empty one starts nothing
    [Test]
    [Arguments("- - A - - B", "249-272: 24 120 265 409, 272-295: 24 120 265 409", 192.6, 336.8)]
    [Arguments("A - - _ - B", "249-272: 24 265 409, 272-295: 24 265 409", 144.4, 336.8)]
    public async Task GroupsThatStartLate(string names, string lines, double first, double second)
    {
        var drawing = Columns(Levels(names).Replace("<c:v> </c:v>", "<c:v></c:v>"));

        await Assert.That(Lines(drawing)).IsEqualTo(lines);
        await Assert.That(drawing.Label("A").CentreX).IsEqualTo((float) first).Within(0.6f);
        await Assert.That(drawing.Label("B").CentreX).IsEqualTo((float) second).Within(0.6f);
    }

    [Test]
    public async Task AReversedAxis_TurnsThemRound()
    {
        var drawing = Columns(Levels("A Longer - - - Rest"), Axes(order: "maxMin"));

        await Assert.That(Lines(drawing)).IsEqualTo("249-272: 11 155 348 396, 272-295: 11 155 348 396");
        await Assert.That(drawing.Label("A").CentreX).IsGreaterThan(drawing.Label("Rest").CentreX);
    }

    // The tiers are over the plot, and the names of the outer one at the top of the chart
    [Test]
    public async Task OverColumns()
    {
        var drawing = Columns(Levels(years), Axes(place: "high"));

        await Assert.That(Lines(drawing)).IsEqualTo("5-28: 24 216 409, 28-51: 24 216 409");
        await IsAt(drawing.Label("2024"), 120.1, 11.9);
    }

    // At the right of the plot they read up it too, their first line nearest
    [Test]
    public async Task PastBars()
    {
        var drawing = Across(Levels(years), Axes(across: true, place: "high"));

        await Assert.That(Lines(drawing, across: true)).IsEqualTo("362-388: 11 144 277, 388-415: 11 144 277");
        await IsAt(drawing.Label("2024"), 396.8, 210.4);
    }

    // In as much of the axis as its categories have, and the tier is as deep as it is
    [Test]
    public async Task ALongName_Wraps()
    {
        const string name = "Alpha_bravo_charlie_delta_echo_foxtrot_golf_hotel_india_juliet_kilo_lima_mike_november_oscar_papa_quebec";
        var columns = Columns(Levels($"{name} - - - b"));
        await Assert.That(Lines(columns)).IsEqualTo("220-243: 24 216 409, 243-295: 24 216 409");
        await Assert.That(columns.Label(name.Replace('_', ' ')).Height).IsEqualTo(43.9f).Within(0.1f);
        await Assert.That(columns.Label("b").CentreY).IsEqualTo(258.1f).Within(0.6f);

        // Beside bars a shorter name is at the side of the plot
        var bars = Across(Levels($"{name} - - - b"));
        await Assert.That(Lines(bars, across: true)).IsEqualTo("5-90: 11 144 277, 90-116: 11 144 277");
        await Assert.That(bars.Label("b").CentreX).IsEqualTo(71.7f).Within(0.6f);
    }

    // No more than half of the chart is any level's
    [Test]
    [Arguments(300, 8)]
    [Arguments(640, 19)]
    public async Task AVeryLongName_IsCutShort(int width, int lines)
    {
        var name = string.Join('_', Enumerable.Repeat("foxtrot golf hotel india", 60)).Replace(' ', '_');
        var drawing = Draw(
            Space(ChartXml.Bars(Series(0, "20 35 12 28 31 9 24 15", categories: Levels($"{name} - - - b")), direction: "bar"), Axes(across: true), automaticLayout: true),
            width,
            300);

        await Assert.That(drawing.Labels.Single(_ => _.Text.StartsWith("foxtrot golf hotel india foxtrot", StringComparison.Ordinal)).Height / 14.65).IsEqualTo(lines).Within(0.05);
        await Assert.That(drawing.Texts.Count(_ => _.EndsWith('…'))).IsEqualTo(1);
    }

    // Under columns a word longer than its categories is kept whole, and beside bars it is broken
    [Test]
    public async Task ALongWord()
    {
        var word = new string('W', 60);

        await Assert.That(Columns(Levels($"{word} - - - b")).Label(word).Height).IsLessThan(15);
        await Assert.That(Across(Levels($"{word} - - - b")).Label(word).Height).IsEqualTo(73.2f).Within(0.1f);
    }

    // Names with no room are turned a quarter, and never half way
    [Test]
    public async Task InnermostNames_AreTurnedAQuarter()
    {
        var levels = Levels(years);
        foreach (var quarter in new[] {"Q1", "Q2", "Q3", "Q4"})
        {
            levels = levels.Replace(quarter, "Constantinople");
        }

        var drawing = Columns(levels);
        await Assert.That(drawing.Labels.Where(_ => _.Text == "Constantinople").All(_ => _.Rotation == -90)).IsTrue();
        await Assert.That(Lines(drawing)).IsEqualTo("189-272: 24 216 409, 272-295: 24 216 409");
    }

    // The name of categories whose first has no label has none either
    [Test]
    public async Task ASkippedLabel_TakesItsGroupsName()
    {
        var drawing = Columns(Levels(years), Axes(axis: "<c:tickLblSkip val=\"3\"/>" + tiered));

        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => _[0] is 'Q' || _.StartsWith("202", StringComparison.Ordinal)))).IsEqualTo("Q1 Q4 Q3 2024");
    }

    [Test]
    public async Task NoAxisLine_NoLinesBetweenThem()
    {
        var drawing = Columns(Levels(years), Axes(line: NoFill));

        await Assert.That(drawing.Strokes(axisColor)).IsEmpty();
        await IsAt(drawing.Label("2024"), 120.1, 287.4);
    }

    // Each category's label holds the names that start with it, one under another. An axis that does not say is one
    // of these.
    [Test]
    [Arguments("")]
    [Arguments("<c:noMultiLvlLbl val=\"1\"/>")]
    [Arguments("<c:noMultiLvlLbl/>")]
    public async Task InOneLabel(string axis)
    {
        var drawing = Columns(Levels(years, "North"), Axes(axis: axis));

        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => _[0] == 'Q'))).IsEqualTo("Q1\n2024\nNorth Q2 Q3 Q4 Q1\n2025 Q2 Q3 Q4");
        await Assert.That(Lines(drawing)).IsEqualTo("");
    }

    // Points stand in the middle of their categories whatever the value axis says
    [Test]
    public async Task AnAreasPoints()
    {
        var area = Areas(Series(0, "20 35 12 28 31 9 24 15", categories: Levels(years)));

        float First(string axis) =>
            ChartDrawing.Outline(
                    Draw(Space(area, Axes(axis: axis).Replace("<c:crossAx val=\"1\"/>", "<c:crossAx val=\"1\"/><c:crossBetween val=\"midCat\"/>"), automaticLayout: true), 420, 300)
                        .Filled(Colors[0])
                        .Single())
                .Min(_ => _.X);

        await Assert.That(First(tiered)).IsEqualTo(48).Within(0.6f);
        await Assert.That(First("")).IsEqualTo(24).Within(0.6f);
    }

    // Away from an axis a category is all of its names, the outmost first
    [Test]
    public async Task InALegend()
    {
        var legend = "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>";
        var texts = Draw(Space(Pie(Series(0, "3 2 4 1 1 1 1 1", categories: Levels("- - 2024 - 2025", "North"))), "", legend), 420, 300).Texts;

        await Assert.That(string.Join('|', texts)).IsEqualTo("North Q1|North Q2|North 2024 Q3|North 2024 Q4|North 2025 Q1|North 2025 Q2|North 2025 Q3|North 2025 Q4");
    }

    // A file can say anything: names past the last category, more levels than there is room for, and one long name
    // over many categories
    [Test]
    [Timeout(20_000)]
    public async Task DamagedLevels(Cancel cancel)
    {
        var past = Columns(Levels(years).Replace("idx=\"4\"><c:v>2025", "idx=\"400000000\"><c:v>2025"));
        await Assert.That(Lines(past)).IsEqualTo("249-272: 24 409, 272-295: 24 409");

        var deep = Columns(Levels([.. Enumerable.Repeat(years, 2000)]));
        await Assert.That(deep.Filled(Colors[0]).Sum(_ => _.Height)).IsGreaterThan(10);

        var wide = $"<c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val=\"50000\"/>{Level("a")}{Level(new('W', 200_000))}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>";
        var read = Read(Space(ChartXml.Bars(Series(0, "1 2", categories: wide)), Axes()));
        await Assert.That(read.Categories.Sum(_ => (long) _.Length)).IsLessThan(2_000_000);
    }

    // chart_anchored's bars run across: its quarters given a year
    [Test]
    public async Task InHtml()
    {
        var bytes = ChartPackage.Change(
            "word/chart_anchored/input.docx",
            _ => Regex.Replace(_, "<c:cat>.*?</c:cat>", Levels("2024 - 2025"), RegexOptions.Singleline)
                .Replace("</c:catAx>", $"{tiered}</c:catAx>"));
        var html = DocumentConverter.ConvertToHtml(new MemoryStream(bytes));

        await Assert.That(html).Contains(">2024<");
        await Assert.That(html).Contains(">2025<");
        await Assert.That(Regex.Count(html, "rotate\\(-90")).IsEqualTo(2);
    }
}
