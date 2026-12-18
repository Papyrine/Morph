using DocumentFormat.OpenXml.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A run's <c>w:rFonts</c> applies by attribute over its character style's (ECMA-376 §17.3.2.26):
/// one naming only its complex script or east Asian face keeps the face the style gives the rest of
/// the text. A form's value runs carry <c>w:rFonts w:cs="Times New Roman"</c> under a Times New Roman
/// character style, and Word shows them in Times New Roman; any w:rFonts on the run had kept the
/// style's face from applying, and they were drawn in the theme's Calibri.
/// </summary>
public class CharacterStyleFontTests
{
    [Test]
    public async Task OnlyTheRunsOwnAsciiFace_OverridesTheStyles()
    {
        using var stream = BuildDocument(
            StyledRun(),
            StyledRun(new RunFonts
            {
                ComplexScript = "Times New Roman"
            }),
            StyledRun(new RunFonts
            {
                EastAsia = "MS Mincho"
            }),
            StyledRun(new RunFonts
            {
                Ascii = "Arial",
                HighAnsi = "Arial"
            }),
            StyledRun(new RunFonts
            {
                AsciiTheme = ThemeFontValues.MinorHighAnsi
            }));

        var runs = new DocumentParser().Parse(stream).Elements
            .OfType<ParagraphElement>()
            .Single()
            .Runs;

        await Assert.That(string.Join(", ", runs.Select(_ => _.Properties.FontFamily)))
            .IsEqualTo("Times New Roman, Times New Roman, Times New Roman, Arial, Calibri");
    }

    static W.Run StyledRun(RunFonts? fonts = null)
    {
        var properties = new W.RunProperties(
            new RunStyle
            {
                Val = "Field"
            });
        if (fonts != null)
        {
            properties.Append(fonts);
        }

        return new(
            properties,
            new Text("value"));
    }

    static MemoryStream BuildDocument(params W.Run[] runs)
    {
        var styles = new Styles(
            new DocDefaults(
                new RunPropertiesDefault(
                    new RunPropertiesBaseStyle(
                        new RunFonts
                        {
                            Ascii = "Calibri",
                            HighAnsi = "Calibri"
                        }))),
            new Style(
                new StyleName
                {
                    Val = "Field"
                },
                new StyleRunProperties(
                    new RunFonts
                    {
                        Ascii = "Times New Roman",
                        HighAnsi = "Times New Roman"
                    }))
            {
                Type = StyleValues.Character,
                StyleId = "Field"
            });

        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body(new Paragraph(runs)));
            main.AddNewPart<StyleDefinitionsPart>().Styles = styles;
        }

        stream.Position = 0;
        return stream;
    }
}
