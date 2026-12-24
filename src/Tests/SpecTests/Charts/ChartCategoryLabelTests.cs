using static ChartXml;

/// <summary>
/// A category axis with more labels than it has room for: PowerPoint 16 wraps them, turns them and leaves
/// some out, in that order, where they were set over one another into a black band. The plot is 400pt wide
/// over 50pt of room for them, unless the layout is automatic.
/// </summary>
public class ChartCategoryLabelTests
{
    const string word = "Telecommunications";

    // How far under its axis a 9pt label starts: 0.632 of its size and half a point
    const float under = 0.632f * 9 + 0.5f;

    static readonly string axes = CategoryAxis(labels: true) + ValueAxis();

    static ChartDrawing Columns(int count, string name = "Item", string? axis = null, bool automatic = false, float height = 500) =>
        Draw(
            Space(
                Bars(Series(0, string.Join(' ', Enumerable.Repeat("2", count)), categories: Categories(Enumerable.Range(0, count).Select(_ => $"{name} {_}".Trim())))),
                (axis ?? CategoryAxis(labels: true)) + ValueAxis(),
                automaticLayout: automatic),
            500,
            height);

    static string Turned(string rotation) => $"<c:txPr><a:bodyPr rot=\"{rotation}\"/><a:p><a:pPr><a:defRPr sz=\"900\"/></a:pPr></a:p></c:txPr>";

    // How far apart the labels of so many categories stand, in categories
    static int Step(ChartDrawing drawing, int count) =>
        (int) Math.Round((drawing.Labels[1].CentreX - drawing.Labels[0].CentreX) * count / 400);

    // A line of 9pt text is 11pt high: turned a quarter it takes 11 of the axis, and half that 15.6
    [Test]
    [Arguments(10, "Item", 1, 0)]
    [Arguments(20, "Item", 1, 0)]
    [Arguments(12, word, 1, -45)]
    [Arguments(24, word, 1, -45)]
    [Arguments(30, word, 1, -90)]
    [Arguments(60, "Item", 2, -90)]
    [Arguments(200, "Item", 6, -90)]
    public async Task HowManyAndWhichWay(int count, string name, int step, double rotation)
    {
        var drawing = Columns(count, name);

        await Assert.That(Step(drawing, count)).IsEqualTo(step);
        await Assert.That(drawing.Labels.Select(_ => _.Rotation).Distinct().Single()).IsEqualTo(rotation);
    }

    // The layout's own box leaves 50pt under it, which is all the labels have
    [Test]
    [Arguments(12)]
    [Arguments(30)]
    public async Task ATurnedLabel_LosesWhatPassesTheFoot(int count)
    {
        foreach (var label in Columns(count, word).Labels)
        {
            var turn = Math.Abs(label.Rotation) * Math.PI / 180;

            await Assert.That(label.Text).StartsWith("Teleco").And.EndsWith("…");
            await Assert.That(label.CentreY + (label.Width * Math.Sin(turn) + label.Height * Math.Cos(turn)) / 2).IsBetween(480, 500);
        }
    }

    [Test]
    [Arguments("Item")]
    [Arguments(word)]
    [Arguments("Northern Territory sales")]
    public async Task NoneStandsOnAnother(string name)
    {
        foreach (var count in new[] {2, 5, 8, 13, 21, 34, 55, 89, 144, 233})
        {
            var drawing = Columns(count, name);
            var labels = drawing.Labels;
            for (var index = 1; index < labels.Count; index++)
            {
                var apart = Math.Abs(labels[index].CentreX - labels[index - 1].CentreX);
                var room = labels[index].Rotation == 0
                    ? labels[index].Width
                    : labels[index].Height / (float) Math.Sin(Math.Abs(labels[index].Rotation) * Math.PI / 180);

                await Assert.That(apart).IsGreaterThanOrEqualTo(room - 0.1f);
            }
        }
    }

    // 60 labels were 6.7pt apart
    [Test]
    public async Task ATurnedLabel_HangsFromTheAxis_UnderItsCategory()
    {
        var label = Columns(60).Labels[1];

        await Assert.That(label.CentreX).IsEqualTo(50 + 2.5f * 400 / 60).Within(0.1f);
        await Assert.That(label.CentreY - label.Width / 2).IsEqualTo(450 + under).Within(0.1f);
    }

    // Reading up to the axis, its upper right corner under the middle of its category
    [Test]
    public async Task AHalfTurnedLabel()
    {
        var label = Columns(12, word).Labels[3];
        var half = Math.Sqrt(0.5);
        var x = label.CentreX + label.Width / 2 * half - label.Height / 2 * half;
        var y = label.CentreY - label.Width / 2 * half - label.Height / 2 * half;

        await Assert.That(x).IsEqualTo(50 + 3.5 * 400 / 12).Within(0.1);
        await Assert.That(y).IsEqualTo(450 + under).Within(0.1);
    }

    [Test]
    [Arguments(30, 5, 0)]
    [Arguments(30, 1, -90)]
    [Arguments(60, 1, -90)]
    public async Task ASkipOfItsOwn(int count, int skip, double rotation)
    {
        var name = rotation == 0 ? "Item" : word;
        var drawing = Columns(count, name, CategoryAxis(extra: $"<c:tickLblSkip val=\"{skip}\"/>", labels: true));

        await Assert.That(drawing.Labels.Count).IsEqualTo((count + skip - 1) / skip);
        await Assert.That(drawing.Labels[0].Rotation).IsEqualTo(rotation);
    }

    [Test]
    [Arguments("0", 0)]
    [Arguments("-2700000", -45)]
    [Arguments("-1800000", -30)]
    [Arguments("2700000", 45)]
    [Arguments("5400000", 90)]
    [Arguments("-60000000", -90)]
    public async Task ATurnOfItsOwn(string rotation, double degrees)
    {
        var drawing = Columns(60, axis: CategoryAxis(extra: Turned(rotation), labels: true));
        var room = degrees == 0 ? 15 : 11 / Math.Sin(Math.Abs(degrees) * Math.PI / 180);

        await Assert.That(drawing.Labels.All(_ => _.Rotation == degrees)).IsTrue();
        await Assert.That(Step(drawing, 60) * 400 / 60.0).IsGreaterThanOrEqualTo(room - 0.1);
    }

    // A damaged count of labels to leave out
    [Test]
    [Arguments("0")]
    [Arguments("-3")]
    [Arguments("4000000000")]
    public async Task ASkipThatIsNone(string skip)
    {
        var drawing = Columns(5, axis: CategoryAxis(extra: $"<c:tickLblSkip val=\"{skip}\"/>", labels: true));

        await Assert.That(drawing.Labels.Count).IsBetween(1, 5);
        await Assert.That(drawing.Labels[0].Text).IsEqualTo("Item 0");
    }

    [Test]
    public async Task BarsAcross_LeaveOutWhatHasNoRoom()
    {
        var plot = Bars(Series(0, string.Join(' ', Enumerable.Repeat("2", 60)), categories: Categories(Enumerable.Range(0, 60).Select(_ => $"Item {_}"))), direction: "bar");
        var drawing = Draw(Space(plot, CategoryAxis(labels: true, position: "l") + ValueAxis(position: "b")));

        await Assert.That(drawing.Labels[1].Text).IsEqualTo("Item 2");
        await Assert.That(drawing.Labels.Count).IsEqualTo(30);
        await Assert.That(drawing.Labels.All(_ => _.Rotation == 0)).IsTrue();
    }

    // The plot gives up a line for a second line of label
    [Test]
    public async Task WrappedLabels_TakeTheirLines()
    {
        var one = Columns(5, automatic: true);
        var two = Columns(5, "Northern Territory sales office", automatic: true);
        var line = one.Labels[0].Height;

        await Assert.That(two.Labels[0].Rotation).IsEqualTo(0);
        await Assert.That(two.Labels[0].Height).IsEqualTo(2 * line).Within(0.01f);
        await Assert.That(Foot(one) - Foot(two)).IsEqualTo(line).Within(0.01f);
        await Assert.That(two.Labels[0].Y + two.Labels[0].Height).IsLessThanOrEqualTo(500);
    }

    // A name with a line break of its own had the box of one line
    [Test]
    public async Task ABrokenLabel()
    {
        var upright = Columns(4, "North\nand South", automatic: true);
        var turned = Columns(30, "Telecommunications\nand", automatic: true);

        await Assert.That(upright.Labels[0].Rotation).IsEqualTo(0);
        await Assert.That(upright.Labels[0].Height).IsEqualTo(2 * Columns(4).Labels[0].Height).Within(0.01f);
        await Assert.That(turned.Labels[0].Text).IsEqualTo("Telecommunications and 0");
    }

    // The layout's own box leaves 50pt under it, and these take six lines of 11
    [Test]
    public async Task WrappedLabels_PushTheLayoutsPlotUp()
    {
        var drawing = Columns(5, "Northern Territory and Western region sales office of the South-eastern operations group");
        var depth = drawing.Labels.Max(_ => _.Height);

        await Assert.That(drawing.Labels.All(_ => _.Rotation == 0)).IsTrue();
        await Assert.That(depth).IsGreaterThan(50);
        await Assert.That(Foot(drawing)).IsEqualTo(500 - depth - under).Within(0.01f);
        await Assert.That(drawing.Labels.All(_ => _.Y + _.Height <= 500.01f)).IsTrue();
        await Assert.That(Foot(Columns(5, "Northern Territory sales office"))).IsEqualTo(450).Within(0.01f);
    }

    // Long turned labels keep to the foot of the chart and off its left edge, and lose their last words
    // before the plot loses more than half its height
    [Test]
    public async Task LongTurnedLabels_LeaveHalfTheChart()
    {
        const string name = "Internationalisation-and-telecommunications for the South-eastern operations office number";
        var drawing = Columns(12, name, automatic: true, height: 200);

        await Assert.That(drawing.Labels.All(_ => _.Rotation == -45)).IsTrue();
        await Assert.That(Foot(drawing)).IsGreaterThanOrEqualTo(99.9f);
        await Assert.That(drawing.Labels.All(_ => _.Text.EndsWith('…'))).IsTrue();
        foreach (var label in drawing.Labels)
        {
            var reach = (label.Width + label.Height) / 2 * Math.Sqrt(0.5);

            await Assert.That(label.CentreX - reach).IsGreaterThanOrEqualTo(0);
            await Assert.That(label.CentreY + reach).IsLessThanOrEqualTo(200);
        }
    }

    [Test]
    public async Task A3DChart()
    {
        var plot = Bars(Series(0, string.Join(' ', Enumerable.Repeat("2", 100)), categories: Categories(Enumerable.Range(0, 100).Select(_ => $"Item {_}")))).Replace("barChart", "bar3DChart");
        var drawing = Draw(Space(plot, axes, automaticLayout: true));

        await Assert.That(drawing.Labels.All(_ => _.Rotation == -90)).IsTrue();
        await Assert.That(drawing.Labels[1].CentreX - drawing.Labels[0].CentreX).IsGreaterThanOrEqualTo(drawing.Labels[0].Height - 0.1f);
        await Assert.That(drawing.Labels.All(_ => _.CentreY + _.Width / 2 <= 500)).IsTrue();
    }

    // chart_anchored's bars stood up, and its quarters given names that need turning
    [Test]
    public async Task InHtml()
    {
        static string Html(string name)
        {
            var bytes = ChartPackage.Change(
                "word/chart_anchored/input.docx",
                _ => Regex.Replace(_.Replace("<c:barDir val=\"bar\"/>", "<c:barDir val=\"col\"/>"), "<c:v>(Q[1-4])</c:v>", $"<c:v>{name}$1</c:v>"));
            return DocumentConverter.ConvertToHtml(new MemoryStream(bytes));
        }

        await Assert.That(Html("")).DoesNotContain("rotate(-45");
        await Assert.That(Regex.Matches(Html("Internationalisation-and-telecommunications-"), "<g transform=\"rotate\\(-45 [\\d.]+ [\\d.]+\\)\"><foreignObject [^>]*>").Count).IsEqualTo(4);
        await Assert.That(Html("the quarter of the year that is called ")).Contains("white-space: normal; text-align: center");
    }

    // The foot of the plot: of its columns
    static float Foot(ChartDrawing drawing) =>
        drawing.Filled(Colors[0]).Max(_ => _.Y + _.Height);
}
