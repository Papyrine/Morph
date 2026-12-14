/// <summary>
/// Terms and descriptions — paragraphs in the styles Morph's HTML import gives <c>&lt;dt&gt;</c> and
/// <c>&lt;dd&gt;</c>, or OfficeIMO's <c>Html</c>-prefixed ones — in a row are a <c>&lt;dl&gt;</c> in
/// the HTML export, so a definition list survives HTML to HTML.
/// </summary>
public class DefinitionListExportTests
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

    static readonly ParagraphElement prose = Para(TextRun("A paragraph of prose."));

    static string Html(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new() {EmitDocument = false});

    static int Count(string html, string text) =>
        html.Split(text).Length - 1;

    [Test]
    public async Task TermsAndDescriptions_AreADefinitionList()
    {
        var html = Html(
            prose,
            Styled("Apple", "DefinitionTerm"),
            Styled("A fruit.", "DefinitionDescription"),
            Styled("Carrot", "DefinitionTerm"),
            Styled("A root.", "DefinitionDescription"),
            prose);

        await Assert.That(Count(html, "<dl")).IsEqualTo(1);
        await Assert.That(Count(html, "<dt>")).IsEqualTo(2);
        await Assert.That(Count(html, "<dd style=\"margin: 0\">")).IsEqualTo(2);
        await Assert.That(html.IndexOf("</dl>", StringComparison.Ordinal)).IsLessThan(html.LastIndexOf("A paragraph of prose.", StringComparison.Ordinal));
    }

    [Test]
    public async Task OfficeImosStyles_AreADefinitionList()
    {
        var html = Html(Styled("Apple", "HtmlDefinitionTerm"), Styled("A fruit.", "HtmlDefinitionDescription"));

        await Assert.That(html).Contains("<dl");
        await Assert.That(html).Contains("<dt>");
    }

    [Test]
    public async Task TermsAlone_AreParagraphs()
    {
        var html = Html(Styled("Apple", "DefinitionTerm"), Styled("Carrot", "DefinitionTerm"));

        await Assert.That(html).DoesNotContain("<dl");
        await Assert.That(html).Contains("Carrot");
    }

    [Test]
    public async Task HtmlToHtml_KeepsTheDefinitionList()
    {
        var html = await HtmlConverter.ConvertToHtml(
            "<html><body><p>Before</p><dl><dt>Apple</dt><dd>A fruit.</dd></dl><p>After</p></body></html>",
            new HtmlExportOptions
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("<dl");
        await Assert.That(html.IndexOf("<dt>", StringComparison.Ordinal)).IsLessThan(html.IndexOf("Apple", StringComparison.Ordinal));
        await Assert.That(html.IndexOf("<dd", StringComparison.Ordinal)).IsLessThan(html.IndexOf("A fruit.", StringComparison.Ordinal));
        await Assert.That(html.IndexOf("</dl>", StringComparison.Ordinal)).IsLessThan(html.IndexOf("After", StringComparison.Ordinal));
    }
}
