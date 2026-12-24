// Morph has its own Run and Paragraph in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A <c>w:ruby</c> — a phonetic guide over its base text — keeps its base text in every output (the
/// parser used to drop the whole element), and the text exporters write the guide as
/// <c>&lt;ruby&gt;</c>/<c>&lt;rt&gt;</c>. How the pages draw one is <see cref="RubyGuideTests"/>.
/// </summary>
public class RubyExportTests
{
    static MemoryStream Package(params OpenXmlElement[] runs)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(new W.Body(new W.Paragraph(runs)));
        }

        stream.Position = 0;
        return stream;
    }

    static W.Run Ruby(string guide, params OpenXmlElement[] baseRuns) =>
        Ruby(new W.Run(new W.Text(guide)), W.RubyAlignValues.DistributeSpace, baseRuns);

    static W.Run Ruby(W.Run guide, W.RubyAlignValues alignment, params OpenXmlElement[] baseRuns) =>
        new(
            new W.Ruby(
                new W.RubyProperties(
                    new W.RubyAlign
                    {
                        Val = alignment
                    },
                    new W.PhoneticGuideTextFontSize
                    {
                        Val = "13"
                    }),
                new W.RubyContent(guide),
                new W.RubyBase(baseRuns)));

    static MemoryStream Kanji() =>
        Package(
            new W.Run(new W.Text("読む")),
            Ruby("かん", new W.Run(new W.Text("漢"))),
            Ruby("じ", new W.Run(new W.Text("字"))));

    [Test]
    public async Task TheParser_KeepsTheBaseTextAndTheGuide()
    {
        var document = new DocumentParser().Parse(Kanji());
        var runs = ((ParagraphElement) document.Elements[0]).Runs;

        await Assert.That(string.Concat(runs.Select(_ => _.Text))).IsEqualTo("読む漢字");
        await Assert.That(runs.Single(_ => _.Text == "漢").Ruby?.Text).IsEqualTo("かん");
        await Assert.That(runs.Single(_ => _.Text == "字").Ruby?.Text).IsEqualTo("じ");
    }

    [Test]
    public async Task Html_WritesRuby()
    {
        var html = DocumentConverter.ConvertToHtml(
            Kanji(),
            new()
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("<ruby>");
        await Assert.That(html).Contains("""漢</span><rt style="font-size: 6.5pt; font-kerning: normal;">かん</rt></ruby>""");
        await Assert.That(html).Contains("""字</span><rt style="font-size: 6.5pt; font-kerning: normal;">じ</rt></ruby>""");
    }

    [Test]
    public async Task Html_KeepsNeighboursApart()
    {
        // The two guides stay two rubies, and the plain text before them is not drawn into either.
        var html = DocumentConverter.ConvertToHtml(Kanji(), new HtmlExportOptions
        {
            EmitDocument = false
        });

        await Assert.That(html.Split("<ruby>").Length - 1).IsEqualTo(2);
        await Assert.That(html).DoesNotContain("読む<rt>");
    }

    [Test]
    public async Task Markdown_FallsBackToInlineHtml()
    {
        var markdown = DocumentConverter.ConvertToMarkdown(Kanji());

        await Assert.That(markdown).Contains("読む<ruby>漢<rt>かん</rt></ruby><ruby>字<rt>じ</rt></ruby>");
    }

    [Test]
    public async Task SeveralBaseRuns_JoinUnderOneGuide()
    {
        var document = new DocumentParser().Parse(
            Package(
                Ruby(
                    "とうきょう",
                    new W.Run(new W.Text("東")),
                    new W.Run(new W.Text("京")))));
        var run = ((ParagraphElement) document.Elements[0]).Runs.Single();

        await Assert.That(run.Text).IsEqualTo("東京");
        await Assert.That(run.Ruby?.Text).IsEqualTo("とうきょう");
    }

    [Test]
    public async Task AnEmptyGuide_LeavesTheBaseAsPlainText()
    {
        var document = new DocumentParser().Parse(Package(Ruby("", new W.Run(new W.Text("漢")))));
        var run = ((ParagraphElement) document.Elements[0]).Runs.Single();

        await Assert.That(run.Text).IsEqualTo("漢");
        await Assert.That(run.Ruby).IsNull();
    }

    [Test]
    public async Task AFormattedBase_KeepsItsFormatting()
    {
        var html = DocumentConverter.ConvertToHtml(
            Package(
                Ruby(
                    "かん",
                    new W.Run(
                        new W.RunProperties(new W.Bold()),
                        new W.Text("漢")))),
            new HtmlExportOptions
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("""<strong>漢</strong></span><rt style="font-size: 6.5pt; font-kerning: normal;">かん</rt></ruby>""");
    }

    // CSS has a word for all but a guide at the right, and spreads one unless told otherwise
    [Test]
    [Arguments("center", """<ruby style="ruby-align: center">""")]
    [Arguments("distributeLetter", """<ruby style="ruby-align: space-between">""")]
    [Arguments("distributeSpace", "<ruby>")]
    [Arguments("left", """<ruby style="ruby-align: start">""")]
    [Arguments("right", "<ruby>")]
    [Arguments("rightVertical", """<ruby style="ruby-position: inter-character">""")]
    public async Task Html_SaysHowTheGuideStands(string alignment, string start)
    {
        var html = DocumentConverter.ConvertToHtml(
            Package(Ruby(new W.Run(new W.Text("かん")), new(alignment), new W.Run(new W.Text("漢")))),
            new HtmlExportOptions
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains(start + "<span");
    }

    // The guide keeps what Word keeps of its look, and none of what it leaves off
    [Test]
    public async Task Html_GivesTheGuideItsLook()
    {
        var guide = new W.Run(
            new W.RunProperties(
                new W.Bold(),
                new W.Caps(),
                new W.Color
                {
                    Val = "FF0000"
                },
                new W.FontSize
                {
                    Val = "40"
                }),
            new W.Text("abc"));
        var html = DocumentConverter.ConvertToHtml(
            Package(Ruby(guide, W.RubyAlignValues.Center, new W.Run(new W.Text("漢")))),
            new HtmlExportOptions
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("""<rt style="font-size: 6.5pt; font-kerning: normal; color: #ff0000; text-transform: uppercase;">abc</rt></ruby>""");
    }
}
