/// <summary>
/// The HTML export does not paginate, but a page the author started (a page break, a section that
/// starts a page, a paragraph that breaks before itself) starts a page again when the HTML is
/// printed. Each is an empty block that breaks after it, so the screen shows nothing of it.
/// </summary>
public class HtmlPageBreakExportTests
{
    const string pageBreak = """<div style="break-after: page"></div>""";

    static string Html(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new()
        {
            EmitDocument = false
        });

    static int Breaks(string html) =>
        html.Split(pageBreak).Length - 1;

    [Test]
    public async Task APageBreak_BreaksThePrintedPage()
    {
        var html = Html(Para(TextRun("one")), new PageBreakElement(), Para(TextRun("two")));

        await Assert.That(html).Contains($"one</p>\n{pageBreak}\n<p");
    }

    [Test]
    public async Task ABreakFromWordsPagination_IsNotTheAuthors()
    {
        var html = Html(Para(TextRun("one")), new PageBreakElement
        {
            FromPaginationHint = true
        }, Para(TextRun("two")));

        await Assert.That(Breaks(html)).IsEqualTo(0);
    }

    [Test]
    [Arguments("NextPage", 1)]
    [Arguments("OddPage", 1)]
    [Arguments("EvenPage", 1)]
    [Arguments("Continuous", 0)]
    public async Task ASectionBreak_BreaksThePageOnlyWhereItStartsOne(string type, int breaks)
    {
        var html = Html(Para(TextRun("one")), new SectionBreakElement
        {
            BreakType = Enum.Parse<SectionBreakType>(type)
        }, Para(TextRun("two")));

        await Assert.That(Breaks(html)).IsEqualTo(breaks);
    }

    [Test]
    public async Task AParagraphThatBreaksBeforeItself_StartsAPage()
    {
        var heading = Heading(1, "Chapter two");
        var html = Html(
            Para(TextRun("one")),
            new ParagraphElement
            {
                Runs = heading.Runs,
                Properties = heading.Properties with
                {
                    PageBreakBefore = true
                }
            });

        await Assert.That(html).Contains($"{pageBreak}\n<h1");
    }
}
