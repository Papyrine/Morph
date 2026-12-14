/// <summary>
/// Paragraphs of code — in Word's Code or HTML Preformatted style, or set wholly in a fixed-width
/// face in a document that is not — are one <c>&lt;pre&gt;&lt;code&gt;</c> block in HTML and a fenced
/// block in Markdown.
/// </summary>
public class CodeBlockExportTests
{
    static ParagraphElement Code(string text) =>
        Para(new Run
        {
            Text = text,
            Properties = new()
            {
                FontFamily = "Consolas"
            }
        });

    static ParagraphElement Styled(string text, string styleId) =>
        new()
        {
            Runs = [TextRun(text)],
            Properties = new()
            {
                StyleId = styleId
            }
        };

    static readonly ParagraphElement prose = Para(TextRun("A paragraph of prose, long enough to set the document's body font."));

    static string Html(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new() {EmitDocument = false});

    static string Markdown(params DocumentElement[] elements) =>
        MarkdownExporter.Export(Doc(elements));

    [Test]
    public async Task FixedWidthLines_AreOneCodeBlock()
    {
        var html = Html(prose, Code("var x = 1;"), Code("return x;"), prose);

        await Assert.That(html.Split("<pre class=\"code\"").Length).IsEqualTo(2);
        await Assert.That(html).Contains("var x = 1;</span>\n<span");
        await Assert.That(html).Contains("return x;</span></code></pre>");
    }

    [Test]
    public async Task TheCodeStyle_IsCode() =>
        await Assert.That(Html(prose, Styled("SELECT 1", "Code"))).Contains("<pre class=\"code\"");

    [Test]
    public async Task HtmlPreformatted_IsCode() =>
        await Assert.That(Html(prose, Styled("<b>", "HTMLPreformatted"))).Contains("&lt;b&gt;</code></pre>");

    [Test]
    public async Task ADocumentSetInAFixedWidthFace_IsProse() =>
        await Assert.That(Html(Code("Dear Sir, this letter is typed in Consolas throughout."), Code("Yours faithfully"))).DoesNotContain("<pre");

    [Test]
    public async Task ProseWithAFixedWidthWord_IsProse()
    {
        var paragraph = Para(
            TextRun("Call "),
            new Run
            {
                Text = "Export()",
                Properties = new()
                {
                    FontFamily = "Consolas"
                }
            },
            TextRun(" to write it."));

        await Assert.That(Html(prose, paragraph)).DoesNotContain("<pre");
    }

    [Test]
    public async Task Markdown_FencesTheLines()
    {
        var markdown = Markdown(prose, Code("var x = 1;"), Code("return x;"));

        await Assert.That(markdown).Contains("```\nvar x = 1;\nreturn x;\n```");
    }

    [Test]
    public async Task Markdown_FenceOutlastsBackticksInTheCode()
    {
        var markdown = Markdown(prose, Code("echo ```"), Code("exit"));

        await Assert.That(markdown).Contains("````\necho ```\nexit\n````");
    }

    [Test]
    public async Task ALoneFixedWidthLine_IsProse()
    {
        await Assert.That(Html(prose, Code("This sample is set in Consolas."), prose)).DoesNotContain("<pre");
        await Assert.That(Markdown(prose, Code("This sample is set in Consolas."), prose)).DoesNotContain("```");
    }
}
