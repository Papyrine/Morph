/// <summary>
/// A table of contents is a <c>&lt;nav&gt;</c>, of Word's stored entries or, with
/// <see cref="HtmlExportOptions.RegenerateTableOfContents"/>, of links to the headings written
/// afresh; and <see cref="HtmlExportOptions.PageFields"/> says what a page-numbering field writes.
/// </summary>
public class TableOfContentsExportTests
{
    static ParagraphElement Styled(string text, string styleId) =>
        new()
        {
            Runs = [TextRun(text)],
            Properties = new()
            {
                StyleId = styleId
            }
        };

    // A stored entry, out of date: it names a heading the document no longer has.
    static ParagraphElement Entry(string text, string styleId = "TOC1") =>
        new()
        {
            Runs =
            [
                new()
                {
                    Text = text,
                    Properties = new(),
                    HyperlinkUrl = "#_Toc1"
                }
            ],
            Properties = new()
            {
                StyleId = styleId
            }
        };

    static readonly ParagraphElement prose = Para(TextRun("A paragraph of prose."));

    static ParsedDocument Document(IReadOnlyList<FieldCode>? fieldCodes = null) =>
        new()
        {
            PageSettings = new(),
            Elements =
            [
                Entry("Old introduction"),
                Entry("Old detail", "TOC2"),
                prose,
                Styled("Introduction", "Heading1"),
                Styled("Background", "Heading2"),
                Styled("Detail", "Heading3"),
                Styled("Deep", "Heading4"),
                Styled("Method", "Heading1")
            ],
            FieldCodes = fieldCodes ?? []
        };

    static string Html(ParsedDocument document, bool regenerate) =>
        HtmlExporter.Export(document, new()
        {
            EmitDocument = false,
            RegenerateTableOfContents = regenerate
        });

    [Test]
    public async Task WordsEntries_AreANav()
    {
        var html = Html(Document(), regenerate: false);

        await Assert.That(html).Contains("<nav aria-label=\"Table of contents\">");
        await Assert.That(html).Contains("Old introduction");
        await Assert.That(html.IndexOf("</nav>", StringComparison.Ordinal)).IsLessThan(html.IndexOf("A paragraph of prose.", StringComparison.Ordinal));
    }

    [Test]
    public async Task Regenerated_ListsTheHeadingsAsTheyAre()
    {
        var html = Html(Document(), regenerate: true);

        await Assert.That(html).DoesNotContain("Old introduction");
        await Assert.That(html).Contains("<li><a href=\"#introduction\">Introduction</a>");
        await Assert.That(html).Contains("<li><a href=\"#background\">Background</a>");
        await Assert.That(html).Contains("<li><a href=\"#detail\">Detail</a></li>");
        await Assert.That(html).Contains("<li><a href=\"#method\">Method</a></li>");
        await Assert.That(html).Contains("<h1 id=\"introduction\"");
        await Assert.That(html).Contains("<h3 id=\"detail\"");
    }

    [Test]
    public async Task Regenerated_NestsByLevel()
    {
        var html = Html(Document(), regenerate: true);
        var introduction = html.IndexOf("#introduction", StringComparison.Ordinal);
        var background = html.IndexOf("#background", StringComparison.Ordinal);
        var nested = html.IndexOf("padding-left: 1.5em", StringComparison.Ordinal);

        await Assert.That(nested).IsGreaterThan(introduction);
        await Assert.That(nested).IsLessThan(background);
    }

    [Test]
    public async Task Regenerated_KeepsToTheDefaultLevels() =>
        await Assert.That(Html(Document(), regenerate: true)).DoesNotContain("href=\"#deep\"");

    [Test]
    public async Task Regenerated_TakesTheFieldsLevels()
    {
        var html = Html(
            Document(
            [
                new()
                {
                    Instruction = """TOC \o "1-4" \h \z \u""",
                    Result = ""
                }
            ]),
            regenerate: true);

        await Assert.That(html).Contains("href=\"#deep\"");
    }

    [Test]
    public async Task Regenerated_WithNoHeadings_KeepsWordsEntries()
    {
        var html = Html(Doc(Entry("Old introduction"), prose), regenerate: true);

        await Assert.That(html).Contains("<nav");
        await Assert.That(html).Contains("Old introduction");
    }

    [Test]
    public async Task HeadingIds_DoNotMoveWithRegeneration()
    {
        var document = Doc(Entry("Old"), Styled("Same", "Heading1"), Styled("Same", "Heading1"));

        var regenerated = Html(document, regenerate: true);

        await Assert.That(regenerated).Contains("<h1 id=\"same\"");
        await Assert.That(regenerated).Contains("<h1 id=\"same-1\"");
        await Assert.That(regenerated).Contains("href=\"#same-1\"");
    }

    static ParsedDocument PageNumbered() =>
        Doc(
            Para(
                TextRun("Page "),
                new Run
                {
                    Text = "7",
                    Properties = new(),
                    PageField = PageFieldKind.Page
                },
                TextRun(" of "),
                new Run
                {
                    Text = "12",
                    Properties = new(),
                    PageField = PageFieldKind.NumberOfPages
                }));

    static string PageFields(HtmlPageFields pageFields) =>
        HtmlExporter.Export(PageNumbered(), new()
        {
            EmitDocument = false,
            PageFields = pageFields
        });

    [Test]
    public async Task PageFields_AreOnePageByDefault() =>
        await Assert.That(PageFields(HtmlPageFields.OnePage)).Contains("<p>Page 1 of 1</p>");

    [Test]
    public async Task PageFields_CanKeepWordsNumbers()
    {
        var html = PageFields(HtmlPageFields.Cached);

        await Assert.That(html).Contains("<p>Page 7 of 12</p>");
    }

    [Test]
    public async Task PageFields_CanBeLeftOut()
    {
        var html = PageFields(HtmlPageFields.Omitted);

        await Assert.That(html).Contains("<p>Page  of </p>");
    }

    // A contents panel in a table cell, beside prose in another (as brochures/05 sets one).
    static ParsedDocument CellDocument() =>
        new()
        {
            PageSettings = new(),
            Elements =
            [
                Table(
                    new TableRow
                    {
                        Cells =
                        [
                            new()
                            {
                                Content = [Para(TextRun("Contents")), Entry("Old introduction"), Entry("Old detail", "TOC2"), prose]
                            },
                            Cell("Beside")
                        ]
                    }),
                Styled("Introduction", "Heading1")
            ]
        };

    [Test]
    public async Task EntriesInACell_AreANav()
    {
        var html = Html(CellDocument(), regenerate: false);

        await Assert.That(html.Split("<nav").Length - 1).IsEqualTo(1);
        var nav = html[html.IndexOf("<nav", StringComparison.Ordinal)..html.IndexOf("</nav>", StringComparison.Ordinal)];
        await Assert.That(nav).Contains("Old introduction");
        await Assert.That(nav).Contains("Old detail");
        await Assert.That(nav).DoesNotContain("Contents");
        await Assert.That(nav).DoesNotContain("prose");
        await Assert.That(html.IndexOf("<nav", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<td", html.IndexOf("</nav>", StringComparison.Ordinal), StringComparison.Ordinal));
    }

    [Test]
    public async Task EntriesInACell_Regenerated_ListTheHeadings()
    {
        var html = Html(CellDocument(), regenerate: true);

        await Assert.That(html).DoesNotContain("Old introduction");
        await Assert.That(html).Contains("<li><a href=\"#introduction\">Introduction</a>");
    }

    // A blank paragraph left in a TOC style is no table of contents.
    [Test]
    public async Task ABlankEntry_IsNoNav()
    {
        var blank = new ParagraphElement
        {
            Runs = [],
            Properties = new()
            {
                StyleId = "TOC1"
            }
        };
        var html = Html(
            new()
            {
                PageSettings = new(),
                Elements = [blank, prose]
            },
            regenerate: false);

        await Assert.That(html).DoesNotContain("<nav");
    }
}
