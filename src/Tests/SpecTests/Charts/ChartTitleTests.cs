/// <summary>
/// A chart's title: the look of each of its runs, the lines it goes in and how it is turned. The looks and the
/// lines are PowerPoint 16's (2026-12-24), of titles over a bar chart written with nothing but what is tested;
/// Word 16 draws the same.
/// </summary>
public class ChartTitleTests
{
    const string words = "Alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo lima mike november oscar papa quebec romeo sierra tango uniform victor whiskey xray yankee zulu";

    static string Rich(string paragraphs, string body = "<a:bodyPr/>") =>
        $"<c:title><c:tx><c:rich>{body}<a:lstStyle/>{paragraphs}</c:rich></c:tx><c:overlay val=\"0\"/></c:title>";

    static string Paragraph(string runs, string defaults = "<a:defRPr/>") =>
        $"<a:p><a:pPr>{defaults}</a:pPr>{runs}</a:p>";

    static string Words(string text, string properties = "<a:rPr lang=\"en-US\"/>") =>
        $"<a:r>{properties}<a:t>{text}</a:t></a:r>";

    // A chart of one series, S0, in text of a look, under a title
    static ChartModel Chart(string title, string? text = null)
    {
        var properties = text == null ? "" : $"<c:txPr><a:bodyPr/><a:p><a:pPr>{text}</a:pPr></a:p></c:txPr>";
        var space = ChartXml.Space(ChartXml.Bars(ChartXml.Series(0, "1 2")), automaticLayout: true)
            .Replace("<c:autoTitleDeleted val=\"1\"/>", title);
        return ChartXml.Read(Regex.Replace(space, "<c:txPr>.*?</c:txPr>", properties));
    }

    static string Look(ChartTextRun run) =>
        string.Concat(
            run.Text.Replace('\n', '/'),
            ": ",
            run.Style.FontFamily,
            string.Create(CultureInfo.InvariantCulture, $" {Math.Round(run.Style.SizePoints, 2)} "),
            run.Style.ColorHex) +
        (run.Style.Bold ? " bold" : "") +
        (run.Style.Italic ? " italic" : "") +
        (run.Style.Underline ? " underlined" : "");

    static string Looks(ChartModel chart) =>
        string.Join(" | ", chart.Title!.Runs.Select(Look));

    const string purple = "<a:defRPr sz=\"2400\"><a:solidFill><a:srgbClr val=\"7030A0\"/></a:solidFill><a:latin typeface=\"Georgia\"/></a:defRPr>";

    [Test]
    [Arguments(null, "Calibri 10 000000 bold")]
    [Arguments("<a:defRPr/>", "Calibri 10 000000 bold")]
    [Arguments("<a:defRPr b=\"0\"/>", "Calibri 10 000000")]
    [Arguments("<a:defRPr sz=\"2400\" b=\"1\"/>", "Calibri 28.8 000000 bold")]
    [Arguments(purple, "Georgia 28.8 7030A0 bold")]
    public async Task ATitle_StandsInTheChartsOwnText_BoldAndAFifthLarger(string? text, string look)
    {
        await Assert.That(Looks(Chart(Rich(Paragraph(Words("Title"))), text))).IsEqualTo("Title: " + look);
        await Assert.That(Looks(Chart("<c:title/>", text))).IsEqualTo("S0: " + look);
    }

    // What the first paragraph says holds for every run that does not say otherwise, and what the later ones say
    // for none
    [Test]
    public async Task ARun_KeepsItsOwnLook()
    {
        const string green = "<a:solidFill><a:srgbClr val=\"00B050\"/></a:solidFill>";
        var title = Rich(
            Paragraph(
                Words("Big", $"<a:rPr sz=\"4000\" i=\"1\">{green}</a:rPr>") +
                Words(" small", "<a:rPr b=\"0\" u=\"sng\"><a:latin typeface=\"Consolas\"/></a:rPr>") +
                "<a:br/>" +
                Words("next"),
                "<a:defRPr sz=\"1400\"/>") +
            Paragraph(Words("last"), "<a:defRPr sz=\"900\"/>"));

        await Assert.That(Looks(Chart(title)))
            .IsEqualTo("Big: Calibri 40 00B050 bold italic |  small/: Consolas 14 000000 underlined | next/last: Calibri 14 000000 bold");
    }

    // Written with no a:defRPr it is DrawingML's plain text, and nothing the chart says of its text
    [Test]
    public async Task ATitle_WhoseParagraphSaysNothing_IsArial()
    {
        var bare = $"<a:p>{Words("Title", "")}</a:p>";

        await Assert.That(Looks(Chart(Rich(bare), purple))).IsEqualTo("Title: Arial 18 000000");
        await Assert.That(Looks(Chart(Rich(bare.Replace("<a:r>", "<a:r><a:rPr sz=\"3000\"/>")), purple))).IsEqualTo("Title: Arial 30 000000");
    }

    [Test]
    public async Task ATitle_ShowsTheCellItIsLinkedTo()
    {
        const string linked = "<c:title><c:tx><c:strRef><c:f>S!A1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Linked</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>";

        await Assert.That(Looks(Chart(linked))).IsEqualTo("Linked: Calibri 10 000000 bold");
    }

    // It wraps in eight tenths of the chart's width, a line's last space among it, and is cut to what goes in
    // half of its height, a word only where it is longer than a line
    [Test]
    [Arguments(12, 300, 200, 60, "quebec…", 6)]
    [Arguments(24, 420, 300, 12, "lima", 3)]
    [Arguments(24, 420, 300, 26, "xray…", 5)]
    [Arguments(24, 420, 150, 12, "juliet…", 2)]
    [Arguments(24, 700, 420, 26, "zulu", 4)]
    [Arguments(48, 300, 200, 6, "Alpha…", 1)]
    [Arguments(48, 420, 300, 6, "delta…", 2)]
    public async Task ALongTitle_WrapsAndIsCut(int size, int width, int height, int count, string last, int lines)
    {
        var text = string.Join(' ', Enumerable.Range(0, count).Select(_ => words.Split(' ')[_ % 26]));
        var chart = Chart(Rich(Paragraph(Words(text), $"<a:defRPr sz=\"{size}00\"/>")));
        var label = ChartDrawing.Of(chart, width, height).Labels[^1];

        await Assert.That(label.Text.Split(' ')[^1]).IsEqualTo(last);
        await Assert.That(label.Height / size).IsEqualTo(1.2207f * lines).Within(0.01f);
        await Assert.That(label.Y).IsEqualTo(7.4f).Within(0.01f);
    }

    [Test]
    public async Task AWordLongerThanALine_IsBroken()
    {
        var chart = Chart(Rich(Paragraph(Words("Antidisestablishmentarianism-counterrevolutionaries"), "<a:defRPr sz=\"3600\"/>")));
        var label = ChartDrawing.Of(chart, 420, 300).Labels[^1];

        // PowerPoint's goes one letter further
        await Assert.That(label.Text).IsEqualTo("Antidisestablishmentarianism-counterrevolutiona…");
        await Assert.That(label.Width).IsLessThan(336);
    }

    // Turned about its middle, its box takes what it covers down the chart
    [Test]
    [Arguments("<a:bodyPr/>", 0, 42.0)]
    [Arguments("<a:bodyPr rot=\"-60000000\" vert=\"horz\"/>", 0, 42.0)]
    [Arguments("<a:bodyPr rot=\"0\" vert=\"vert\"/>", 90, 56.1)]
    [Arguments("<a:bodyPr rot=\"0\" vert=\"vert270\"/>", -90, 56.1)]
    [Arguments("<a:bodyPr rot=\"-5400000\" vert=\"horz\"/>", -90, 56.1)]
    [Arguments("<a:bodyPr rot=\"1800000\" vert=\"horz\"/>", 30, 58.2)]
    public async Task ATurnedTitle_TakesWhatItCovers(string body, double rotation, double plot)
    {
        var chart = Chart(Rich(Paragraph(Words("Title"), "<a:defRPr sz=\"1800\"/>"), body)) with
        {
            Plot = new(new ChartPaint("FF00FF"), null)
        };
        var drawing = ChartDrawing.Of(chart, 420, 300);

        await Assert.That(drawing.Label("Title").Rotation).IsEqualTo(rotation);
        await Assert.That(drawing.Label("Title").CentreX).IsEqualTo(210).Within(0.01f);
        await Assert.That(drawing.Filled("FF00FF").Single().Y).IsEqualTo((float) plot).Within(0.3f);
    }

    [Test]
    public async Task InHtml_EachRunIsASpanOfItsOwn()
    {
        var title = Rich(Paragraph(Words("Big", "<a:rPr sz=\"4000\"/>") + Words(" small", "<a:rPr sz=\"1400\" i=\"1\" u=\"sng\"/>")));
        var html = DocumentConverter.ConvertToHtml(new MemoryStream(ChartPackage.Change(
            "word/chart_column_line/input.docx",
            _ => Regex.Replace(_, "<c:title>.*?</c:title>", title))));

        await Assert.That(html).Contains("font-size: 40px; color: #404040\">Big</span>");
        await Assert.That(html).Contains("font-size: 14px; color: #404040; font-style: italic; text-decoration: underline\"> small</span>");
    }
}
