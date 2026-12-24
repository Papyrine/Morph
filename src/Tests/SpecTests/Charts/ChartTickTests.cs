using static ChartXml;

/// <summary>
/// The marks on a chart's axes and the gridlines across its plot. Every number is off the PDF PowerPoint 16 exported
/// of a chart like it (2026-12-25): which marks there are, which way they go and how long they are by their labels'
/// size and face. The plot is 400pt square at 50, 50 and its value axis runs from 0 to 4, unless a test says.
/// </summary>
public class ChartTickTests
{
    const string axisColor = "808080";
    const string gridColor = "00FFFF";

    static string Lined(string marks, double size = 12, string face = "Calibri", string more = "") =>
        $"""
         {marks}
         {more}
         <c:spPr><a:ln w="9525">{Solid(axisColor)}</a:ln></c:spPr>
         <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{(int) (size * 100)}"><a:latin typeface="{face}"/></a:defRPr></a:pPr></a:p></c:txPr>
         """;

    static string Grid(string which) =>
        $"<c:{which}Gridlines><c:spPr><a:ln w=\"9525\">{Solid(gridColor)}</a:ln></c:spPr></c:{which}Gridlines>";

    // Every stroke of a colour, those of one shape among them, but for the axis's own line
    static List<((float X, float Y) From, (float X, float Y) To)> Strokes(ChartDrawing drawing, string color) =>
    [
        .. drawing.Shapes
            .Where(_ => _.Shape is {FillColorHex: null, Subpaths: not null} && _.Shape.LineColorHex == color)
            .SelectMany(shape => shape.Shape.Subpaths!.Select(_ => (Place(shape, _[0]), Place(shape, _[1]))))
    ];

    static (float X, float Y) Place(PlacedShape shape, (double X, double Y) point) =>
        ((float) (shape.X + point.X * shape.Width), (float) (shape.Y + point.Y * shape.Height));

    static string Join(IEnumerable<float> places) =>
        string.Join(' ', places.Select(_ => Math.Round(_, 1).ToString(CultureInfo.InvariantCulture)));

    // The marks of a value axis up the side, from the foot: the places of those that reach so far out and in
    static string Marks(ChartDrawing drawing, bool level)
    {
        var strokes = Strokes(drawing, axisColor)
            .Where(_ => level ? _.From.X == _.To.X && Math.Abs(_.To.Y - _.From.Y) < 100 : _.From.Y == _.To.Y && Math.Abs(_.To.X - _.From.X) < 100);
        return Join(strokes.Select(_ => level ? _.From.X : _.From.Y));
    }

    static ChartDrawing OnValues(string marks, string scaling = "<c:max val=\"4\"/><c:min val=\"0\"/>", string tail = "<c:majorUnit val=\"2\"/>", double size = 12, string face = "Calibri", string grid = "") =>
        Draw(Space(
            Bars(Series(0, "1 2 3 4")),
            CategoryAxis() + ValueAxis(scaling, grid + Lined(marks, size, face, tail))));

    [Test]
    // A third of the face's ascent, and a quarter: 3.8 at 12pt, 7.6 at 24 and at 36 11.4 in Calibri, 10.8 in Arial
    [Arguments(12, "Calibri", 3.8, 2.85)]
    [Arguments(24, "Calibri", 7.6, 5.7)]
    [Arguments(36, "Calibri", 11.4, 8.5)]
    [Arguments(36, "Arial", 10.8, 8.2)]
    public async Task MarksAreAsLongAsTheirLabelsAreTall(double size, string face, double major, double minor)
    {
        foreach (var (marks, length) in new[] {(ChartXml.Marks("out"), major), (ChartXml.Marks("none", "out"), minor)})
        {
            var stroke = Strokes(OnValues(marks, size: size, face: face), axisColor)[1];
            await Assert.That((double) Math.Abs(stroke.To.X - stroke.From.X)).IsEqualTo(length).Within(0.15);
        }
    }

    [Test]
    [Arguments("out", 46.2, 50)]
    [Arguments("in", 50, 53.8)]
    [Arguments("cross", 46.2, 53.8)]
    public async Task AMarkGoesOutInOrAcross(string way, double left, double right)
    {
        var stroke = Strokes(OnValues(ChartXml.Marks(way)), axisColor)[1];
        await Assert.That((double) Math.Min(stroke.From.X, stroke.To.X)).IsEqualTo(left).Within(0.05);
        await Assert.That((double) Math.Max(stroke.From.X, stroke.To.X)).IsEqualTo(right).Within(0.05);
    }

    [Test]
    public async Task AnAxisThatDoesNotSay_HasBothKindsOnBothSides()
    {
        // Without the elements, which ChartXml writes for an axis with none of its own
        var chart = Space(Bars(Series(0, "1 2 3 4")), CategoryAxis() + ValueAxis(extra: Lined("", more: "<c:majorUnit val=\"4\"/>")).Replace(ChartXml.Marks(), ""));
        var reach = Strokes(Draw(chart), axisColor).Skip(1).Select(_ => Math.Abs(_.To.X - _.From.X)).ToList();
        await Assert.That(reach.Count(_ => _ is > 7.5f and < 7.8f)).IsEqualTo(2);
        await Assert.That(reach.Count(_ => _ is > 5.6f and < 5.9f)).IsEqualTo(6);
    }

    [Test]
    // At each step, and at every minor unit or each fifth of a step, the steps' own places among them
    [Arguments("out", "none", "<c:majorUnit val=\"2\"/>", "450 250 50")]
    [Arguments("none", "out", "<c:majorUnit val=\"2\"/>", "450 410 370 330 290 250 210 170 130 90 50")]
    [Arguments("none", "out", "<c:majorUnit val=\"2\"/><c:minorUnit val=\"1\"/>", "450 350 250 150 50")]
    [Arguments("none", "out", "<c:majorUnit val=\"1\"/><c:minorUnit val=\"3\"/>", "450 150")]
    public async Task MarksUpAValueAxis(string major, string minor, string tail, string expected) =>
        await Assert.That(Marks(OnValues(ChartXml.Marks(major, minor), tail: tail), false)).IsEqualTo(expected);

    [Test]
    // From 3 by tens: 3, 13, 23, 33, with minor ones every 2 from 3
    public async Task MarksAreCountedFromTheAxisesFoot()
    {
        var drawing = OnValues(ChartXml.Marks("none", "out"), "<c:max val=\"23\"/><c:min val=\"3\"/>", "<c:majorUnit val=\"10\"/>");
        await Assert.That(Marks(drawing, false)).IsEqualTo("450 410 370 330 290 250 210 170 130 90 50");
    }

    [Test]
    // At 2 to 9 times each power, by a minor unit of 10 or none; by powers of 5 at 2, 3 and 4 times each
    [Arguments(10, 100, "", 19)]
    [Arguments(10, 100, "<c:minorUnit val=\"10\"/>", 19)]
    [Arguments(5, 25, "", 9)]
    [Arguments(2, 8, "", 4)]
    public async Task MarksUpALogarithmicAxis(int logBase, int greatest, string tail, int count)
    {
        var drawing = OnValues(ChartXml.Marks("none", "out"), $"<c:logBase val=\"{logBase}\"/><c:max val=\"{greatest}\"/><c:min val=\"1\"/>", tail);
        await Assert.That(Marks(drawing, false).Split(' ').Length).IsEqualTo(count);
    }

    static ChartDrawing OnCategories(string marks, string more = "", string points = "1 2 3 4", bool onTicks = false, string values = "") =>
        Draw(Space(
            onTicks ? Lines(LineSeries(0, points)) : Bars(Series(0, points)),
            CategoryAxis(extra: Lined(marks, more: more)) + ValueAxis(extra: values + (onTicks ? "<c:crossBetween val=\"midCat\"/>" : ""))));

    [Test]
    // Between categories, or on them where the points are; minor ones halfway, and one more at the last
    [Arguments("out", "none", "", "1 2 3 4", false, "50 150 250 350 450")]
    [Arguments("none", "out", "", "1 2 3 4", false, "100 200 300 400 450")]
    [Arguments("out", "none", "", "1 2 3 4 5", true, "50 150 250 350 450")]
    [Arguments("none", "out", "", "1 2", true, "250 450")]
    [Arguments("out", "none", "<c:tickMarkSkip val=\"3\"/>", "1 2 3 4 5 6 7 8 9 9", false, "50 170 290 410")]
    [Arguments("none", "out", "<c:tickMarkSkip val=\"3\"/>", "1 2 3 4 5 6 7 8 9 9", false, "110 230 350 410")]
    [Arguments("out", "none", "<c:tickLblSkip val=\"2\"/>", "1 2 3 4", false, "50 150 250 350 450")]
    public async Task MarksAlongCategories(string major, string minor, string more, string points, bool onTicks, string expected) =>
        await Assert.That(Marks(OnCategories(ChartXml.Marks(major, minor), more, points, onTicks), true)).IsEqualTo(expected);

    [Test]
    // A crossing at the greatest value puts what is outside on the other side, and labels elsewhere do not
    [Arguments("", 450, 453.8)]
    [Arguments("<c:crosses val=\"max\"/>", 46.2, 50)]
    [Arguments("<c:crossesAt val=\"4\"/>", 50, 53.8)]
    public async Task OutIsWhereLabelsBesideTheAxisStand(string crossing, double top, double bottom)
    {
        var stroke = Strokes(OnCategories(ChartXml.Marks("out"), crossing), axisColor)[1];
        await Assert.That((double) Math.Min(stroke.From.Y, stroke.To.Y)).IsEqualTo(top).Within(0.05);
        await Assert.That((double) Math.Max(stroke.From.Y, stroke.To.Y)).IsEqualTo(bottom).Within(0.05);
    }

    [Test]
    public async Task AnAxisWithNoLineOrDeleted_HasNoMarks()
    {
        var axis = CategoryAxis(extra: Lined(ChartXml.Marks("out", "out")));
        var plot = Bars(Series(0, "1 2 3 4"));
        await Assert.That(Strokes(Draw(Space(plot, axis + ValueAxis())), axisColor)).IsNotEmpty();
        await Assert.That(Strokes(Draw(Space(plot, axis.Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>") + ValueAxis())), axisColor)).IsEmpty();
        await Assert.That(Draw(Space(plot, axis.Replace(Solid(axisColor), NoFill) + ValueAxis())).Shapes.Count).IsEqualTo(4);
    }

    [Test]
    // None where the category axis's line is, none of the minor ones at a step's own, all of them without steps' own
    [Arguments("major", "2", false, "450 250 50")]
    [Arguments("major", "2", true, "250 50")]
    [Arguments("minor", "2", true, "410 370 330 290 250 210 170 130 90 50")]
    [Arguments("minor major", "2", true, "410 370 330 290 210 170 130 90 250 50")]
    public async Task GridlinesAcrossThePlot(string which, string unit, bool lined, string expected)
    {
        var drawing = Draw(Space(
            Bars(Series(0, "1 2 3 4")),
            CategoryAxis(extra: lined ? Lined(ChartXml.Marks()) : "") +
            ValueAxis(extra: string.Concat(which.Split(' ').Select(Grid)) + $"<c:majorUnit val=\"{unit}\"/>")));
        await Assert.That(Join(Strokes(drawing, gridColor).Select(_ => _.From.Y))).IsEqualTo(expected);
    }

    [Test]
    [Arguments("major")]
    [Arguments("minor")]
    public async Task GridlinesWithNoFill_AreNotDrawn(string which)
    {
        var lines = $"<c:{which}Gridlines><c:spPr><a:ln w=\"9525\">{NoFill}</a:ln></c:spPr></c:{which}Gridlines>";
        var drawing = Draw(Space(Bars(Series(0, "1 2 3 4")), CategoryAxis() + ValueAxis(extra: lines)));
        await Assert.That(drawing.Shapes.Count).IsEqualTo(4);
    }

    [Test]
    // Between the categories and halfway along them, but not on a value axis with a line; where a mark is skipped,
    // a minor one between two categories is left out beside major ones
    [Arguments("major", "", true, "150 250 350 450")]
    [Arguments("major", "", false, "50 150 250 350 450")]
    [Arguments("minor", "", true, "100 150 200 250 300 350 400 450")]
    [Arguments("minor major", "", true, "100 200 300 400 150 250 350 450")]
    [Arguments("minor major", "<c:tickMarkSkip val=\"2\"/>", true, "250 450")]
    [Arguments("minor", "<c:tickMarkSkip val=\"2\"/>", true, "150 250 350 450")]
    public async Task GridlinesOfCategories(string which, string more, bool lined, string expected)
    {
        var drawing = Draw(Space(
            Bars(Series(0, "1 2 3 4")),
            CategoryAxis(extra: string.Concat(which.Split(' ').Select(Grid)) + more) + ValueAxis(extra: lined ? Lined(ChartXml.Marks()) : "")));
        await Assert.That(Join(Strokes(drawing, gridColor).Select(_ => _.From.X))).IsEqualTo(expected);
    }

    [Test]
    public async Task ASecondAxis_HasMarksAndGridlinesOfItsOwn()
    {
        var plots = Bars(Series(0, "1 2 3 4")) + Lines(LineSeries(1, "10 20 30 40")).Replace("<c:axId val=\"2\"/>", "<c:axId val=\"3\"/>");
        var second = ValueAxis("<c:max val=\"40\"/><c:min val=\"0\"/>", Grid("major") + Lined(ChartXml.Marks("out"), more: "<c:majorUnit val=\"20\"/>") + "<c:crosses val=\"max\"/>", id: "3", position: "r");
        var drawing = Draw(Space(plots, CategoryAxis() + ValueAxis() + second));
        await Assert.That(Join(Strokes(drawing, gridColor).Select(_ => _.From.Y))).IsEqualTo("450 250 50");
        var mark = Strokes(drawing, axisColor)[1];
        await Assert.That(Join([mark.From.X, mark.To.X])).IsEqualTo("450 453.8");
    }

    [Test]
    // Marks that could not be told apart are a damaged file's
    public async Task AMinorUnitTooSmallToDraw_IsNotDrawn()
    {
        var drawing = OnValues(ChartXml.Marks("none", "out"), tail: "<c:majorUnit val=\"2\"/><c:minorUnit val=\"1E-300\"/>");
        await Assert.That(Marks(drawing, false).Split(' ').Length).IsEqualTo(11);
    }

    [Test]
    public async Task ARadarsValueAxis_IsUpEverySpoke()
    {
        const string radar = "<c:radarChart><c:radarStyle val=\"marker\"/><c:varyColors val=\"0\"/>{0}<c:axId val=\"1\"/><c:axId val=\"2\"/></c:radarChart>";
        var drawing = Draw(Space(radar.Replace("{0}", LineSeries(0, "1 2 3 4 3")), CategoryAxis() + ValueAxis(extra: Lined(ChartXml.Marks("cross")))));
        await Assert.That(Strokes(drawing, axisColor).Count).IsEqualTo(5);
    }
}
