/// <summary>
/// Word kerns only the runs whose <c>w:kern</c> asks for it at their size, and hyphenates only the
/// paragraphs automatic hyphenation reaches, so the export turns the browser's own kerning off and
/// asks for each where Word does it.
/// </summary>
public class HtmlKerningExportTests
{
    static string Html(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new() {EmitDocument = false});

    static ParagraphElement Kerned(double size, double minimum) =>
        Para(new Run
        {
            Text = "AVATAR",
            Properties = new()
            {
                FontSizePoints = size,
                KerningMinFontSizePoints = minimum
            }
        });

    [Test]
    public async Task TheBody_TurnsKerningOff()
    {
        var html = HtmlExporter.Export(Doc(Para(TextRun("Text"))), new());

        await Assert.That(html).Contains("font-kerning: none;");
    }

    [Test]
    public async Task ARunKernedAtItsSize_Kerns()
    {
        var html = Html(Kerned(24, 14));

        await Assert.That(html).Contains("font-kerning: normal");
    }

    [Test]
    public async Task ARunBelowItsKerningSize_DoesNotKern()
    {
        var html = Html(Kerned(11, 14));

        await Assert.That(html).DoesNotContain("font-kerning");
    }

    [Test]
    public async Task AHyphenatedParagraph_Hyphenates()
    {
        var paragraph = new ParagraphElement
        {
            Runs = [TextRun("Antidisestablishmentarianism")],
            Properties = new()
            {
                AutoHyphenation = new()
                {
                    AutoHyphenation = true
                }
            }
        };

        var html = Html(paragraph, Para(TextRun("Plain")));

        await Assert.That(html).Contains("hyphens: auto");
        await Assert.That(html.Split("hyphens: auto").Length).IsEqualTo(2);
    }
}
