/// <summary>
/// With <see cref="HtmlExportOptions.SectionHeadersAndFooters"/>, each section shows its own header
/// and footer — where it changes — rather than one pair standing for the whole document.
/// </summary>
public class SectionHeaderFooterExportTests
{
    static HeaderFooterContent Band(string text) =>
        new()
        {
            Elements = [Para(TextRun(text))]
        };

    static readonly HeaderFooterContent chapterOneHeader = Band("Chapter one header");
    static readonly HeaderFooterContent chapterTwoHeader = Band("Chapter two header");
    static readonly HeaderFooterContent sharedFooter = Band("Shared footer");
    static readonly HeaderFooterContent titleHeader = Band("Title page header");

    static ParsedDocument Document(SectionBands first, SectionBands second, bool secondHasTitlePage = false) =>
        new()
        {
            PageSettings = new()
            {
                Bands = first
            },
            Header = second.Header,
            Footer = second.Footer,
            Elements =
            [
                Para(TextRun("Chapter one text.")),
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.NextPage,
                    NewSectionSettings = new()
                    {
                        Bands = second,
                        DifferentFirstPage = secondHasTitlePage
                    }
                },
                Para(TextRun("Chapter two text."))
            ]
        };

    static ParsedDocument TwoChapters() =>
        Document(
            new()
            {
                Header = chapterOneHeader,
                Footer = sharedFooter
            },
            new()
            {
                Header = chapterTwoHeader,
                Footer = sharedFooter
            });

    static string Html(ParsedDocument document, bool sections = true) =>
        HtmlExporter.Export(document, new()
        {
            EmitDocument = false,
            SectionHeadersAndFooters = sections
        });

    static int At(string html, string text) =>
        html.IndexOf(text, StringComparison.Ordinal);

    static int Count(string html, string text) =>
        html.Split(text).Length - 1;

    [Test]
    public async Task EachSection_ShowsItsOwnHeaderWhereItStarts()
    {
        var html = Html(TwoChapters());

        await Assert.That(At(html, "Chapter one header")).IsLessThan(At(html, "Chapter one text."));
        await Assert.That(At(html, "Chapter one text.")).IsLessThan(At(html, "Chapter two header"));
        await Assert.That(At(html, "Chapter two header")).IsLessThan(At(html, "Chapter two text."));
        await Assert.That(Count(html, "<header class=\"doc-header\">")).IsEqualTo(2);
    }

    [Test]
    public async Task AFooterSharedBySections_IsWrittenOnceAtTheEnd()
    {
        var html = Html(TwoChapters());

        await Assert.That(Count(html, "Shared footer")).IsEqualTo(1);
        await Assert.That(At(html, "Shared footer")).IsGreaterThan(At(html, "Chapter two text."));
    }

    [Test]
    public async Task ADifferentFooter_IsWrittenBeforeTheBreak()
    {
        var html = Html(
            Document(
                new()
                {
                    Header = chapterOneHeader,
                    Footer = Band("Chapter one footer")
                },
                new()
                {
                    Header = chapterOneHeader,
                    Footer = sharedFooter
                }));

        await Assert.That(At(html, "Chapter one footer")).IsLessThan(At(html, "break-after: page"));
        await Assert.That(At(html, "Chapter one footer")).IsGreaterThan(At(html, "Chapter one text."));
        await Assert.That(Count(html, "Chapter one header")).IsEqualTo(1);
        await Assert.That(At(html, "Shared footer")).IsGreaterThan(At(html, "Chapter two text."));
    }

    [Test]
    public async Task ATitlePageSection_ShowsItsFirstPageHeader()
    {
        var html = Html(
            Document(
                new()
                {
                    Header = chapterOneHeader
                },
                new()
                {
                    Header = chapterTwoHeader,
                    FirstPageHeader = titleHeader
                },
                secondHasTitlePage: true));

        await Assert.That(html).Contains("Title page header");
        await Assert.That(html).DoesNotContain("Chapter two header");
    }

    [Test]
    public async Task TurnedOff_OneHeaderStandsForTheDocument()
    {
        var html = Html(TwoChapters(), sections: false);

        await Assert.That(Count(html, "<header class=\"doc-header\">")).IsEqualTo(1);
        await Assert.That(html).Contains("Chapter two header");
        await Assert.That(html).DoesNotContain("Chapter one header");
    }

    [Test]
    public async Task WithoutHeadersAndFooters_NoSectionShowsOne()
    {
        var html = HtmlExporter.Export(TwoChapters(), new()
        {
            EmitDocument = false,
            SectionHeadersAndFooters = true,
            WriteHeadersAndFooters = false
        });

        await Assert.That(html).Contains("Chapter one text.");
        await Assert.That(html).Contains("Chapter two text.");
        await Assert.That(html).DoesNotContain("doc-header\">");
        await Assert.That(html).DoesNotContain("doc-footer\">");
    }
}
