/// <summary>
/// An internal link (<c>w:hyperlink/@w:anchor</c>, which every TOC entry is) is written as
/// <c>href="#name"</c>, so the bookmark it names has to be in the export: an empty
/// <c>&lt;span id&gt;</c> at the start of the bookmark's paragraph. Only bookmarks a link names
/// are written, so Word's <c>_GoBack</c> and an unlisted <c>_Toc</c> add nothing.
/// </summary>
public class HtmlBookmarkExportTests
{
    static string Export(IReadOnlyList<Bookmark> bookmarks, params DocumentElement[] elements) =>
        HtmlExporter.Export(
            new()
            {
                PageSettings = new(),
                Elements = elements,
                Bookmarks = bookmarks
            },
            new()
            {
                EmitDocument = false
            });

    static Bookmark Bookmark(string name, ParagraphElement paragraph) =>
        new()
        {
            Id = name,
            Name = name,
            ParagraphIndex = 0,
            Paragraph = paragraph
        };

    [Test]
    public async Task ATocEntry_LinksToItsHeadingsBookmark()
    {
        var heading = Heading(1, "Introduction");
        var html = Export(
            [Bookmark("_Toc100", heading)],
            Para(TextRun("Introduction", url: "#_Toc100")),
            heading);

        await Assert.That(html).Contains("""<a href="#_Toc100" """);
        await Assert.That(html).Contains("""<h1 id="introduction" style="line-height: 1.32"><span id="_Toc100"></span>Introduction</h1>""");
    }

    [Test]
    public async Task ACrossReference_LinksToABookmarkInAParagraph()
    {
        var target = Para(TextRun("The figures are below."));
        var html = Export(
            [Bookmark("Figures", target)],
            Para(TextRun("see the figures", url: "#Figures")),
            target);

        await Assert.That(html).Contains("""<p><span id="Figures"></span>The figures are below.</p>""");
    }

    [Test]
    public async Task ABookmarkNoLinkNames_IsLeftOut()
    {
        var paragraph = Para(TextRun("Typing stopped here."));
        var html = Export([Bookmark("_GoBack", paragraph)], paragraph);

        await Assert.That(html).DoesNotContain("_GoBack");
    }

    [Test]
    public async Task ABookmarkInAnEmptyParagraph_IsWrittenInItsSpacer()
    {
        var empty = Para();
        var html = Export(
            [Bookmark("Top", empty)],
            empty,
            Para(TextRun("back to top", url: "#Top")));

        await Assert.That(html).Contains("""<span id="Top"></span>&nbsp;</p>""");
    }

    [Test]
    public async Task ABookmarkInATabbedParagraph_IsWrittenInItsFirstSegment()
    {
        var tabbed = new ParagraphElement
        {
            Runs =
            [
                TextRun("Chapter one"),
                new()
                {
                    IsTab = true,
                    Text = "\t"
                },
                TextRun("5")
            ],
            Properties = new()
            {
                SpacingAfterPoints = 8,
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 450,
                        Alignment = TabAlignment.Right,
                        Leader = TabLeader.Dot
                    }
                ]
            }
        };
        var html = Export(
            [Bookmark("ChapterOne", tabbed)],
            Para(TextRun("chapter one", url: "#ChapterOne")),
            tabbed);

        await Assert.That(html).Contains("""<span id="ChapterOne"></span>Chapter one""");
    }

    /// <summary>
    /// A heading's id is a slug of its text, which a bookmark's name can be too: the heading
    /// takes the next free slug, so both ids stay unique.
    /// </summary>
    [Test]
    public async Task AHeadingSlug_KeepsClearOfABookmarksId()
    {
        var target = Para(TextRun("Background reading."));
        var html = Export(
            [Bookmark("introduction", target)],
            Para(TextRun("read this first", url: "#introduction")),
            Heading(1, "Introduction"),
            target);

        await Assert.That(html).Contains("""<h1 id="introduction-1" """);
        await Assert.That(html).Contains("""<span id="introduction"></span>Background reading.""");
    }

    /// <summary>
    /// The notes and comments have ids of the exporter's own ("fn-1"), which a heading's slug
    /// could match: "Fn 1" slugs to the first footnote's id.
    /// </summary>
    [Test]
    public async Task AHeadingSlug_KeepsClearOfANotesId()
    {
        var html = HtmlExporter.Export(
            new()
            {
                PageSettings = new(),
                Elements =
                [
                    Heading(1, "Fn 1"),
                    Heading(1, "Comment 2"),
                    Para(TextRun("Cited"), FootnoteRef("1"))
                ],
                Footnotes =
                [
                    new()
                    {
                        Id = "1",
                        Text = "The note."
                    }
                ]
            },
            new()
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("""<h1 id="fn-1-1" """);
        await Assert.That(html).Contains("""<h1 id="comment-2-1" """);
        await Assert.That(html).Contains("""<li id="fn-1">""");
    }
}
