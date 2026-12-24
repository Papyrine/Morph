using SkiaSharp;

/// <summary>
/// A full stop and a colon stand on the baseline, kerned or not. Calibri's <c>kern</c> feature kerns pairs and
/// also lifts those two and the underscore by 168 of its 2048 units, wherever they are; Word kerns the pairs and
/// lifts nothing, a leader's dots included (Word 16, 2026-12-25: no glyph of <c>TO:a._</c> at 48pt has an offset
/// in the XPS, in compatibility modes 12 and 15, with <c>w:kern</c>, without, and with ligatures).
/// </summary>
public class FullStopPaintTests
{
    const string kern = """<w:kern w:val="2"/>""";
    const string stretched = """<w:w w:val="150"/>""";
    const string leader = """<w:tabs><w:tab w:val="left" w:leader="dot" w:pos="7000"/></w:tabs>""";

    [Test]
    [Arguments(". :", "", "")]
    [Arguments(". :", kern, "")]
    [Arguments(". :", kern + stretched, "")]
    [Arguments(". :", kern + """<w:spacing w:val="60"/>""", "")]
    [Arguments("</w:t><w:tab/><w:t>", "", leader)]
    [Arguments("</w:t><w:tab/><w:t>", kern, leader)]
    public async Task StandsOnTheBaseline(string text, string properties, string paragraph)
    {
        const int dpi = 144;
        const int size = 72;
        var docx = TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(text, properties), paragraph), font: "Calibri", size: size);
        var baseline = TextEffectDocument.Lines(docx)[0].Baseline * dpi / 72;
        foreach (var (painter, page) in ShapePainters.Draw(TextEffectDocument.Parse(docx), dpi))
        {
            using (page)
            {
                // The lift is 12 pixels here, and the dot's own foot half of one under the baseline
                await Assert.That((double) Foot(page)).IsBetween(baseline - 2, baseline + 3).Because($"{painter}: {text}, {properties}");
            }
        }
    }

    // The row under the lowest ink
    static int Foot(SKBitmap page)
    {
        for (var y = page.Height - 1; y >= 0; y--)
        {
            for (var x = 0; x < page.Width; x++)
            {
                if (page.GetPixel(x, y).Red < 128)
                {
                    return y + 1;
                }
            }
        }

        return 0;
    }
}
