using static ChartXml;

/// <summary>
/// The entries a file takes out of a chart's legend (<c>c:legendEntry</c>), as PowerPoint 16 does
/// (2026-12-25): each is the number of an entry in the order the legend lists them, not of a series.
/// </summary>
public class ChartLegendEntryTests
{
    const string blue = "0000FF";

    static string Legend(string position, params string[] gone) =>
        $"<c:legend><c:legendPos val=\"{position}\"/>{string.Concat(gone)}<c:overlay val=\"0\"/></c:legend>";

    static string Gone(string index, string delete = "<c:delete val=\"1\"/>") =>
        $"<c:legendEntry><c:idx val=\"{index}\"/>{delete}</c:legendEntry>";

    static string[] All(string indexes) => [.. indexes.Split(' ').Select(_ => Gone(_))];

    static string Three => Series(0, "1 3") + Series(1, "2 1") + Series(2, "1 2");

    static string Listed(string plots, string legend) =>
        string.Join(' ', Draw(Space(plots, chart: legend)).Texts.Where(_ => _[0] == 'S'));

    [Test]
    [Arguments("0", "S1 S2")]
    [Arguments("1", "S0 S2")]
    [Arguments("0 2", "S1")]
    [Arguments("0 1 2", "")]
    // What is no entry's number
    [Arguments("3", "S0 S1 S2")]
    [Arguments("-1", "S0 S1 S2")]
    [Arguments("9999999999", "S0 S1 S2")]
    [Arguments("first", "S0 S1 S2")]
    public async Task ByNumber(string gone, string listed) =>
        await Assert.That(Listed(Bars(Three), Legend("r", All(gone)))).IsEqualTo(listed);

    [Test]
    [Arguments("<c:delete/>", "S1 S2")]
    [Arguments("<c:delete val=\"0\"/>", "S0 S1 S2")]
    [Arguments("<c:txPr><a:bodyPr/><a:p/></c:txPr>", "S0 S1 S2")]
    public async Task OnlyWhatIsDeleted(string entry, string listed) =>
        await Assert.That(Listed(Bars(Three), Legend("r", Gone("0", entry)))).IsEqualTo(listed);

    // Counted as they are listed, the last series first
    [Test]
    [Arguments("r", "S1 S0")]
    [Arguments("b", "S1 S2")]
    public async Task InTheLegendsOwnOrder(string position, string listed) =>
        await Assert.That(Listed(Bars(Three, "stacked"), Legend(position, Gone("0")))).IsEqualTo(listed);

    // Over every plot of a combination
    [Test]
    [Arguments("1", "S0 S2")]
    [Arguments("2", "S0 S1")]
    public async Task OfACombination(string gone, string listed) =>
        await Assert.That(Listed(Bars(Series(0, "1 3") + Series(1, "2 1")) + Lines(LineSeries(2, "1 2")), Legend("r", Gone(gone)))).IsEqualTo(listed);

    [Test]
    public async Task OfAPie()
    {
        var texts = Draw(Space(Pie(Series(0, "3 2 1", categories: Categories(["One", "Two", "Three"]))), "", Legend("r", Gone("1")))).Texts;

        await Assert.That(texts).IsEquivalentTo(["One", "Three"]);
    }

    // The room is that of the entries left, and of none of them 12pt
    [Test]
    [Arguments("r")]
    [Arguments("l")]
    [Arguments("b")]
    [Arguments("t")]
    public async Task ALegendOfNone_KeepsItsMargins(string position)
    {
        var plot = Properties(Solid(blue));
        var drawn = Draw(
                Space(Bars(Series(0, "1 3")), CategoryAxis().Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>") + ValueAxis().Replace("<c:delete val=\"0\"/>", "<c:delete val=\"1\"/>"), Legend(position, Gone("0")), automaticLayout: true)
                    .Replace("</c:plotArea>", $"{plot}</c:plotArea>"),
                400,
                400)
            .Filled(blue)
            .Single();

        var (across, along) = position is "r" or "l" ? (drawn.Width, drawn.Height) : (drawn.Height, drawn.Width);
        await Assert.That(across).IsEqualTo(366).Within(0.05f);
        await Assert.That(along).IsEqualTo(378).Within(0.05f);
    }

    // chart_anchored's bars run across, so its legend's first is the second series
    [Test]
    public async Task InHtml()
    {
        static string Html(string entry)
        {
            var bytes = ChartPackage.Change(
                "word/chart_anchored/input.docx",
                _ => _.Replace("<c:legendPos val=\"b\"/>", $"<c:legendPos val=\"b\"/>{entry}"));
            return DocumentConverter.ConvertToHtml(new MemoryStream(bytes));
        }

        await Assert.That(Html("")).Contains(">South<");
        var html = Html(Gone("0"));
        await Assert.That(html).DoesNotContain(">South<");
        await Assert.That(html).Contains(">North<");
    }
}
