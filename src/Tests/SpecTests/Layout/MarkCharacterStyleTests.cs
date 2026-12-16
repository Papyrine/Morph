using DocumentFormat.OpenXml.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A paragraph mark's <c>w:rStyle</c> sizes its line inside a table cell, ranking above the
/// paragraph style chain and below the mark's own <c>w:sz</c>. newsletters/04's page-3 byline cell
/// ends with an empty paragraph whose mark names the 12pt "Brown Author Name" character style and
/// nothing else, under an 11pt chain. Word stands that line as a 12pt line: its XPS (2026-12-16) put
/// the line's baseline 15.6pt below the byline's, at 12pt Euphemia's ascent below its top. The
/// cell path had read the mark's size off the paragraph chain alone and measured it at 11pt.
/// </summary>
public class MarkCharacterStyleTests
{
    [Test]
    public async Task An_empty_cell_paragraph_takes_its_size_and_face_from_its_marks_character_style()
    {
        using var stream = BuildDocument();
        var document = new DocumentParser().Parse(stream);
        var paragraphs = document.Elements
            .OfType<TableElement>()
            .Single()
            .Rows[0]
            .Cells[0]
            .Content
            .OfType<ParagraphElement>()
            .ToList();

        // The style alone: its 12pt Arial over the defaults' 11pt Calibri.
        await Assert.That(paragraphs[0].Properties.ParagraphMarkFontSizePoints).IsEqualTo(12);
        await Assert.That(paragraphs[0].Properties.ParagraphMarkFontFamily).IsEqualTo("Arial");

        // The mark's own w:sz still wins over the style.
        await Assert.That(paragraphs[1].Properties.ParagraphMarkFontSizePoints).IsEqualTo(18);
        await Assert.That(paragraphs[1].Properties.ParagraphMarkFontFamily).IsEqualTo("Arial");

        // No style: the defaults.
        await Assert.That(paragraphs[2].Properties.ParagraphMarkFontSizePoints).IsEqualTo(11);
        await Assert.That(paragraphs[2].Properties.ParagraphMarkFontFamily).IsEqualTo("Calibri");
    }

    static Paragraph EmptyParagraph(params OpenXmlElement[] markProperties) =>
        new(new W.ParagraphProperties(new ParagraphMarkRunProperties(markProperties)));

    static MemoryStream BuildDocument()
    {
        var styles = new Styles(
            new DocDefaults(
                new RunPropertiesDefault(
                    new RunPropertiesBaseStyle(
                        new RunFonts
                        {
                            Ascii = "Calibri",
                            HighAnsi = "Calibri"
                        },
                        new FontSize
                        {
                            Val = "22"
                        }))),
            new Style(
                new StyleName
                {
                    Val = "Byline"
                },
                new StyleRunProperties(
                    new RunFonts
                    {
                        Ascii = "Arial",
                        HighAnsi = "Arial"
                    },
                    new FontSize
                    {
                        Val = "24"
                    }))
            {
                Type = StyleValues.Character,
                StyleId = "Byline"
            });

        var cell = new W.TableCell(
            EmptyParagraph(
                new RunStyle
                {
                    Val = "Byline"
                }),
            EmptyParagraph(
                new RunStyle
                {
                    Val = "Byline"
                },
                new FontSize
                {
                    Val = "36"
                }),
            EmptyParagraph(
                new W.Color
                {
                    Val = "8A7760"
                }));
        var table = new Table(new W.TableRow(cell));
        var body = new Body(table, new Paragraph());

        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(body);
            main.AddNewPart<StyleDefinitionsPart>().Styles = styles;
        }

        stream.Position = 0;
        return stream;
    }
}
