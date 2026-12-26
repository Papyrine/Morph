using SkiaSharp;

/// <summary>
/// A bold run whose resolved face is not itself bold must still render bold.
///
/// Two ways in. The family may ship no bold member — "Franklin Gothic Book" bundles only the 400
/// face and its italic — or the family NAME may carry a lighter weight, which deliberately
/// outranks the bold flag for face selection (see <c>FontHelpers.ResolveTargetWeight</c>: a bold
/// run in "Segoe UI Semilight" must still resolve Semilight rather than jumping to a different
/// family member). Either way Word draws the run bold — resumes/07's "Company, location" and its
/// SKILLS labels, in "Franklin Gothic Book", among them. Gating on the NAME-derived target weight
/// would never fire there: it resolves 400 against a 400 face.
/// </summary>
public class SyntheticBoldTests
{
    [Test]
    // weight word in the name, and no bold face bundled
    [Arguments("Franklin Gothic Book")]
    // name weight deliberately outranks bold for face selection
    [Arguments("Segoe UI Semilight")]
    // control: a family that does bundle a real bold face
    [Arguments("Arial")]
    public async Task BoldRun_RendersHeavierThanRegular(string fontFamily)
    {
        var regular = InkPixels(fontFamily, bold: false);
        var bold = InkPixels(fontFamily, bold: true);

        await Assert.That(bold).IsGreaterThan(regular);
    }

    static int InkPixels(string fontFamily, bool bold)
    {
        var document = new ParsedDocument
        {
            PageSettings = new()
            {
                WidthPoints = 300,
                HeightPoints = 120,
                MarginTop = 10,
                MarginBottom = 10,
                MarginLeft = 10,
                MarginRight = 10
            },
            Elements =
            [
                new ParagraphElement
                {
                    Runs =
                    [
                        new()
                        {
                            Text = "Company, location",
                            Properties = new()
                            {
                                FontFamily = fontFamily,
                                FontSizePoints = 24,
                                Bold = bold
                            }
                        }
                    ]
                }
            ]
        };

        byte[]? png = null;
        SkiaDocumentConverter.RenderPagesCounted(
            document,
            new()
            {
                Dpi = 150,
                FontDirectory = ProjectFonts.Directory
            },
            write =>
            {
                using var memory = new MemoryStream();
                write(memory);
                png ??= memory.ToArray();
            });

        using var bitmap = SKBitmap.Decode(png);
        var ink = 0;
        for (var y = 0; y < bitmap.Height; y++)
        {
            for (var x = 0; x < bitmap.Width; x++)
            {
                if (bitmap.GetPixel(x, y).Red < 128)
                {
                    ink++;
                }
            }
        }

        return ink;
    }
}
