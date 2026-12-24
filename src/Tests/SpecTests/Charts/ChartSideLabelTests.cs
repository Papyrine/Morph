using static ChartXml;

/// <summary>
/// The names up the side of bars that run across, and what they leave the axis under the plot. Every expected place
/// is read off PowerPoint 16's PDF of the same chart (2026-12-24), Calibri at 12pt.
/// </summary>
public class ChartSideLabelTests
{
    const string alphabet = "Alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november oscar papa quebec romeo sierra tango uniform victor whiskey xray yankee zulu";

    // So many words from the one numbered so
    static string Words(int count, int start = 0)
    {
        var words = alphabet.Split(' ');
        return string.Join(' ', Enumerable.Range(start, count).Select(_ => words[_ % words.Length]));
    }

    static string Text(string body = "<a:bodyPr/>") =>
        $"<c:txPr>{body}<a:p><a:pPr><a:defRPr sz=\"1200\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:pPr></a:p></c:txPr>";

    static ChartDrawing Bars(IEnumerable<string> names, float width = 420, string values = "20 35 12 28", string body = "<a:bodyPr/>", string scaling = "", string valueExtra = "", string skip = "") =>
        Draw(
            Space(
                ChartXml.Bars(Series(0, values, categories: Categories(names)), direction: "bar"),
                CategoryAxis(extra: Text(body) + skip, labels: true, position: "l") + ValueAxis(scaling, Text() + valueExtra, labels: true, position: "b"),
                automaticLayout: true),
            width,
            300);

    // Where the bars start, which is on the axis their names stand beside
    static float Axis(ChartDrawing drawing) =>
        drawing.Filled(Colors[0]).Min(_ => _.X);

    static string Turned(int degrees) =>
        $"<a:bodyPr rot=\"{degrees * 60000}\" vert=\"horz\"/>";

    // A name has half of what the plot could be wide, and wraps in it
    [Test]
    public async Task ALongName_Wraps()
    {
        var drawing = Bars(Enumerable.Range(0, 4).Select(_ => Words(10, _)));

        await Assert.That(Axis(drawing)).IsEqualTo(208.45f).Within(0.3f);

        // Two lines, centred on each other, and as wide as the longer of them against the axis
        var name = drawing.Label(Words(10));
        await Assert.That(name.Height).IsEqualTo(29.3f).Within(0.1f);
        await Assert.That(name.CentreX).IsEqualTo(105.0f).Within(0.5f);
        await Assert.That(name.CentreY).IsEqualTo(drawing.Filled(Colors[0])[0].Y + drawing.Filled(Colors[0])[0].Height / 2).Within(1.5f);
    }

    [Test]
    [Arguments(2, 81.15f)]
    [Arguments(4, 140.75f)]
    public async Task AShortName_TakesItsOwnWidth(int words, float axis)
    {
        var drawing = Bars(Enumerable.Range(0, 4).Select(_ => Words(words, _ * (words / 4 + 1))));

        await Assert.That(Axis(drawing)).IsEqualTo(axis).Within(0.3f);
        await Assert.That(drawing.Labels.All(_ => _.Height < 15)).IsTrue();
    }

    // On as many lines as its category's band holds, the last ended where there is more, and placed as it would be
    // without the ellipsis
    [Test]
    public async Task ANameDeeperThanItsBand_IsCutShort()
    {
        var drawing = Bars(Enumerable.Range(0, 4).Select(_ => Words(30, _)));

        await Assert.That(drawing.Texts.Where(_ => _.EndsWith('…')).Distinct()).IsEquivalentTo(["sierra tango uniform victor whiskey…", "uniform victor whiskey xray yankee…", "victor whiskey xray yankee zulu Alpha…"]);
        await Assert.That(Axis(drawing)).IsEqualTo(208.45f).Within(0.3f);

        var above = drawing.Labels.First(_ => _.Text.StartsWith("Alpha", StringComparison.Ordinal));
        var ending = drawing.Labels.First(_ => _.Text.StartsWith("sierra", StringComparison.Ordinal));
        await Assert.That(above.Height).IsEqualTo(43.9f).Within(0.1f);
        await Assert.That(ending.Y).IsEqualTo(above.Y + above.Height).Within(0.01f);
        await Assert.That(ending.CentreX - above.CentreX).IsEqualTo(4.1f).Within(0.2f);
    }

    // One word longer than that is broken, and leaves the bars their half
    [Test]
    [Arguments(300, 145.75f)]
    [Arguments(420, 209.75f)]
    [Arguments(640, 316.55f)]
    public async Task AWordTooLong_IsBroken(int width, float axis)
    {
        var drawing = Bars(Enumerable.Repeat(new string('W', 60), 4), width);

        await Assert.That(Axis(drawing)).IsEqualTo(axis).Within(0.3f);
        await Assert.That(drawing.Labels.Where(_ => _.Text.Contains('W')).Min(_ => _.X)).IsEqualTo(6.5f).Within(1.1f);
    }

    [Test]
    [Arguments(-45, 115.05f, 11f, 239.15f)]
    [Arguments(45, 115.05f, 45.75f, 271.25f)]
    [Arguments(-90, 46.95f, 11f, 271.25f)]
    [Arguments(90, 46.95f, 11f, 271.25f)]
    public async Task ATurnOfItsOwn(int rotation, float axis, float top, float foot)
    {
        var names = Enumerable.Range(0, 4).Select(_ => Words(4, _ * 2)).ToList();
        var drawing = Bars(names, body: Turned(rotation));

        var bars = drawing.Filled(Colors[0]);
        await Assert.That(Axis(drawing)).IsEqualTo(axis).Within(0.4f);
        await Assert.That(bars.Min(_ => _.Y)).IsEqualTo(top).Within(0.4f);
        await Assert.That(bars.Max(_ => _.Y + _.Height)).IsEqualTo(foot).Within(0.4f);
        await Assert.That(names.All(_ => drawing.Label(_).Rotation == rotation)).IsTrue();

        // It reaches as far as the axis, less the gap, and no further
        var turn = rotation * Math.PI / 180;
        foreach (var name in names)
        {
            var label = drawing.Label(name);
            var half = (label.Width * Math.Abs(Math.Cos(turn)) + label.Height * Math.Abs(Math.Sin(turn))) / 2;
            await Assert.That(label.CentreX + half).IsEqualTo(axis - 11.1).Within(1);
        }
    }

    // A skip gives each name the bands it leaves out
    [Test]
    public async Task ASkip_LeavesNamesOut()
    {
        var drawing = Bars(Enumerable.Range(0, 4).Select(_ => Words(4, _ * 2)), skip: "<c:tickLblSkip val=\"2\"/>");

        await Assert.That(drawing.Texts.Count(_ => _.Contains(' '))).IsEqualTo(2);
        await Assert.That(Axis(drawing)).IsEqualTo(139.45f).Within(0.3f);
    }

    // What names take can leave an axis's numbers less than their own width apart: every second is drawn then, and
    // the axis still ends where it did
    [Test]
    [Arguments(240f, "0 2000000", 0.667f)]
    [Arguments(300f, "0 1000000 2000000", 0.8f)]
    [Arguments(360f, "0 500000 1000000 1500000 2000000 2500000", 1f)]
    public async Task NumbersInTheWayOfEachOther_AreEverySecondOne(float width, string ticks, float reached)
    {
        var drawing = Bars(Enumerable.Repeat("WWWWWWWWW", 3), width, "1407407 2345678 703703");

        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => !_.StartsWith('W')))).IsEqualTo(ticks);

        // The longest bar is as much of the plot as its value is of the axis's end, and the last number where its is
        var longest = drawing.Filled(Colors[0]).Max(_ => _.Width);
        var last = drawing.Label(ticks.Split(' ')[^1]);
        var plot = (last.CentreX - Axis(drawing)) / reached;
        await Assert.That(longest / plot).IsEqualTo(width < 300 ? 0.782f : 0.938f).Within(0.01f);
    }

    // A unit of the axis's own stands, however near the numbers come
    [Test]
    public async Task AUnitOfTheAxiss_IsKept()
    {
        var drawing = Bars(Enumerable.Repeat(new string('W', 60), 3), 200, "20000 35000 12000", valueExtra: "<c:majorUnit val=\"5000\"/>");

        await Assert.That(drawing.Texts.Count(_ => _.EndsWith('0'))).IsEqualTo(9);
    }

    // An axis writes no more than nine characters of a number out, and a data label eleven
    [Test]
    public async Task ABillion()
    {
        const string shown = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/></c:dLbls>";
        var drawing = Draw(
            Space(
                ChartXml.Bars(Series(0, "1000000000 -400000000", shown)),
                CategoryAxis() + ValueAxis("", Text(), labels: true),
                automaticLayout: true),
            420,
            300);

        await Assert.That(drawing.Texts).Contains("1000000000");
        await Assert.That(string.Join(' ', drawing.Texts.Where(_ => _.Contains('E') || _ is "800000000"))).IsEqualTo("-6E+08 -4E+08 -2E+08 800000000 1E+09 1.2E+09");
    }

    // chart_anchored's bars run across: its quarters given long names, and those turned
    [Test]
    public async Task InHtml()
    {
        static string Html(string body)
        {
            var bytes = ChartPackage.Change(
                "word/chart_anchored/input.docx",
                _ => Regex.Replace(_, "<c:v>(Q[1-4])</c:v>", "<c:v>the quarter of the year that is called by everyone who counts them $1</c:v>")
                    .Replace("<a:bodyPr/>", $"<a:bodyPr {body}/>"));
            return DocumentConverter.ConvertToHtml(new MemoryStream(bytes));
        }

        await Assert.That(Html("")).Contains("white-space: normal; text-align: center");
        await Assert.That(Html("rot=\"-2700000\"")).Contains("rotate(-45");
    }
}
