// Morph has its own Run and Paragraph in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A <c>w:ruby</c> — a phonetic guide over its base text — keeps its base text in every output (the
/// parser used to drop the whole element), and the text exporters write the guide as
/// <c>&lt;ruby&gt;</c>/<c>&lt;rt&gt;</c>.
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
        new(
            new W.Ruby(
                new W.RubyProperties(new W.RubyAlign
                {
                    Val = W.RubyAlignValues.DistributeSpace
                }),
                new W.RubyContent(new W.Run(new W.Text(guide))),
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
        await Assert.That(runs.Single(_ => _.Text == "漢").RubyText).IsEqualTo("かん");
        await Assert.That(runs.Single(_ => _.Text == "字").RubyText).IsEqualTo("じ");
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
        await Assert.That(html).Contains("漢</span><rt>かん</rt></ruby>");
        await Assert.That(html).Contains("字</span><rt>じ</rt></ruby>");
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
        await Assert.That(run.RubyText).IsEqualTo("とうきょう");
    }

    [Test]
    public async Task AnEmptyGuide_LeavesTheBaseAsPlainText()
    {
        var document = new DocumentParser().Parse(Package(Ruby("", new W.Run(new W.Text("漢")))));
        var run = ((ParagraphElement) document.Elements[0]).Runs.Single();

        await Assert.That(run.Text).IsEqualTo("漢");
        await Assert.That(run.RubyText).IsNull();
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

        await Assert.That(html).Contains("<strong>漢</strong></span><rt>");
        await Assert.That(html).Contains("<rt>かん</rt></ruby>");
    }
}
