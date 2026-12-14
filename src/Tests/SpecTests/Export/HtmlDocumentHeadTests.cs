// Morph has its own Run and Paragraph in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// The HTML document's head says what the page is: its language (screen readers, hyphenation, the
/// choice of CJK faces), its title (the tab, bookmarks), and that it is laid out for the device's
/// width, which a phone otherwise zooms out to a desktop's.
/// </summary>
public class HtmlDocumentHeadTests
{
    static string Html(ParsedDocument document) =>
        HtmlExporter.Export(document);

    static string Head(string html) =>
        html[..html.IndexOf("<style>", StringComparison.Ordinal)];

    [Test]
    public async Task TheHead_CarriesTheTitleAndLanguage()
    {
        var document = new ParsedDocument
        {
            PageSettings = new(),
            Elements = [Para(TextRun("Text."))],
            Metadata = new()
            {
                Title = "Annual <report>",
                Language = "de-DE"
            }
        };

        var head = Head(Html(document));

        await Assert.That(head).StartsWith("<!doctype html>\n<html lang=\"de-DE\">\n<head>\n<meta charset=\"utf-8\">\n");
        await Assert.That(head).Contains("""<meta name="viewport" content="width=device-width, initial-scale=1">""");
        await Assert.That(head).Contains("<title>Annual &lt;report&gt;</title>");
    }

    [Test]
    public async Task WithNoTitle_TheTitleStylesTextIsTheTitle()
    {
        var head = Head(Html(Doc(Para(TextRun("Intro.")), Styled("Title", TextRun("Quarterly results")), Heading(2, "Sales"))));

        await Assert.That(head).Contains("<title>Quarterly results</title>");
        await Assert.That(head).StartsWith("<!doctype html>\n<html>\n");
    }

    /// <summary>A heading is as often a section of the document as its name.</summary>
    [Test]
    public async Task WithNeither_ThereIsNoTitle()
    {
        var head = Head(Html(Doc(Heading(1, "Call to order"), Para(TextRun("Just text.")))));

        await Assert.That(head).DoesNotContain("<title>");
    }

    [Test]
    public async Task TheParser_ReadsTheCorePropertiesAndTheDefaultLanguage()
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(new W.Body(new W.Paragraph(new W.Run(new W.Text("Body text.")))));
            var styles = mainPart.AddNewPart<StyleDefinitionsPart>();
            styles.Styles = new(
                new W.DocDefaults(
                    new W.RunPropertiesDefault(
                        new W.RunPropertiesBaseStyle(
                            new W.Languages
                            {
                                Val = "fr-FR"
                            }))));
            package.PackageProperties.Title = "Rapport";
            package.PackageProperties.Creator = "Ann";
        }

        stream.Position = 0;
        var html = DocumentConverter.ConvertToHtml(stream);

        await Assert.That(html).StartsWith("<!doctype html>\n<html lang=\"fr-FR\">");
        await Assert.That(Head(html)).Contains("<title>Rapport</title>");
    }

    [Test]
    public async Task WithNoDefaultLanguage_TheThemeFontLanguageIsTheLanguage()
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(new W.Body(new W.Paragraph(new W.Run(new W.Text("Body text.")))));
            var settings = mainPart.AddNewPart<DocumentSettingsPart>();
            settings.Settings = new(new W.ThemeFontLanguages
            {
                Val = "en-GB"
            });
        }

        stream.Position = 0;
        var html = DocumentConverter.ConvertToHtml(stream);

        await Assert.That(html).StartsWith("<!doctype html>\n<html lang=\"en-GB\">");
    }
}
