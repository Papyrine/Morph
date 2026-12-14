// Morph has its own Run and Paragraph in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A paragraph's outline level (<c>w:outlineLvl</c>) is what makes a heading in Word — its
/// navigation pane and its table of contents read it — so a custom style that sets one, or a
/// paragraph that sets its own, is exported as a heading of that level, whatever the style is called.
/// </summary>
public class OutlineLevelHeadingExportTests
{
    static MemoryStream Package()
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(
                new W.Body(
                    Paragraph("ChapterTitle", null, "Chapter one"),
                    Paragraph("SectionTitle", null, "Inherited section"),
                    Paragraph(null, 2, "Direct third level"),
                    Paragraph("ChapterTitle", 9, "Body text again"),
                    Paragraph(null, null, "Plain text")));
            var styles = mainPart.AddNewPart<StyleDefinitionsPart>();
            styles.Styles = new(
                new W.Style(
                    new W.StyleName
                    {
                        Val = "Chapter Title"
                    },
                    new W.StyleParagraphProperties(new W.OutlineLevel
                    {
                        Val = 0
                    }))
                {
                    Type = W.StyleValues.Paragraph,
                    StyleId = "ChapterTitle"
                },
                // Based on ChapterTitle: its own level 1 wins over the level 0 it inherits.
                new W.Style(
                    new W.StyleName
                    {
                        Val = "Section Title"
                    },
                    new W.BasedOn
                    {
                        Val = "ChapterTitle"
                    },
                    new W.StyleParagraphProperties(new W.OutlineLevel
                    {
                        Val = 1
                    }))
                {
                    Type = W.StyleValues.Paragraph,
                    StyleId = "SectionTitle"
                });
        }

        stream.Position = 0;
        return stream;
    }

    static W.Paragraph Paragraph(string? styleId, int? outlineLevel, string text)
    {
        var properties = new W.ParagraphProperties();
        if (styleId != null)
        {
            properties.Append(new W.ParagraphStyleId
            {
                Val = styleId
            });
        }

        if (outlineLevel != null)
        {
            properties.Append(new W.OutlineLevel
            {
                Val = outlineLevel
            });
        }

        return new(properties, new W.Run(new W.Text(text)));
    }

    [Test]
    public async Task Html_AnOutlineLevelMakesAHeading()
    {
        var html = DocumentConverter.ConvertToHtml(Package());

        await Assert.That(html).Contains("Chapter one</span></h1>");
        await Assert.That(html).Contains("Inherited section</span></h2>");
        await Assert.That(html).Contains("Direct third level</span></h3>");
        await Assert.That(html).DoesNotContain("Body text again</h");
        await Assert.That(html).DoesNotContain("Plain text</h");
    }

    [Test]
    public async Task Markdown_AnOutlineLevelMakesAHeading()
    {
        var markdown = DocumentConverter.ConvertToMarkdown(Package());

        await Assert.That(markdown).Contains("# Chapter one");
        await Assert.That(markdown).Contains("## Inherited section");
        await Assert.That(markdown).Contains("### Direct third level");
        await Assert.That(markdown).DoesNotContain("# Body text again");
        await Assert.That(markdown).DoesNotContain("# Plain text");
    }

    [Test]
    public async Task LevelsPastSix_StopAtH6()
    {
        var html = HtmlExporter.Export(
            Doc(new ParagraphElement
            {
                Runs = [TextRun("Deep")],
                Properties = new()
                {
                    OutlineLevel = 7
                }
            }),
            new()
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("Deep</span></h6>");
    }
}
