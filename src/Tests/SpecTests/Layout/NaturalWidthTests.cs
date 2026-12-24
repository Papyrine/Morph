/// <summary>
/// Word draws a glyph in compatibility mode 15 at the hinted width GDI gives for ClearType natural
/// quality (<see cref="NaturalWidths"/>), read off its XPS on 2026-11-29: at 17ppem (10pt) Century
/// Gothic's i draws 4px and its v 10, though their linear advances (3.40 and 9.42px) round to 3 and
/// 9, while its t draws the 6 its 5.76 rounds to. The table holds only those differences, keyed by
/// the font file's checksum.
/// </summary>
public class NaturalWidthTests
{
    static FontMetrics Face(string file) =>
        FontMetricsReader.Read(ProjectFiles.ProjectDirectory + ".." + "Fonts" + file)!;

    [Test]
    [Arguments('i', 1)]
    [Arguments('v', 1)]
    [Arguments('t', 0)]
    [Arguments('l', 0)]
    public async Task CenturyGothic_DrawsItsHintedWidths(char character, int pixels)
    {
        var widths = Face("Century_Gothic_400.ttf").NaturalWidths;

        await Assert.That(widths).IsNotNull();
        await Assert.That(widths!.Adjustment(17, character)).IsEqualTo(pixels);
    }

    const string kern = """<w:kern w:val="2"/>""";
    const string ligatures = """<w14:ligatures w14:val="standard"/>""";
    const string figures = """<w14:numForm w14:val="oldStyle"/>""";
    const string tracked = """<w:spacing w:val="20"/>""";

    // Where the second character stands is how wide Word draws the first, in pixels of its 120-dpi grid
    // (Word 16, 2026-12-24)
    [Test]
    // Asking for a feature takes the hinted width away, except in the bold simulation
    [Arguments("Franklin Gothic Demi", 24, "", "st", 10)]
    [Arguments("Franklin Gothic Demi", 24, ligatures, "st", 9)]
    [Arguments("Franklin Gothic Demi", 24, figures, "st", 9)]
    [Arguments("Franklin Gothic Demi", 24, "<w:b/>", "st", 11)]
    [Arguments("Franklin Gothic Demi", 24, "<w:b/>" + ligatures, "st", 11)]
    [Arguments("Franklin Gothic Demi", 24, "<w:b/>" + figures, "st", 11)]
    // So does kerning by GPOS, and not by a kern table
    [Arguments("Verdana", 18, "", "hr", 10)]
    [Arguments("Verdana", 18, kern, "hr", 9)]
    [Arguments("Georgia", 22, "", "Kb", 13)]
    [Arguments("Georgia", 22, kern, "Kb", 12)]
    [Arguments("Impact", 24, "", "hr", 11)]
    [Arguments("Impact", 24, kern, "hr", 10)]
    [Arguments("Impact", 24, "<w:b/>" + kern, "hr", 12)]
    [Arguments("Rockwell", 24, "", "hr", 12)]
    [Arguments("Rockwell", 24, kern, "hr", 12)]
    // A tracked run has no ligatures to ask for, and figures still
    [Arguments("Franklin Gothic Book", 24, ligatures, "x n", 8)]
    [Arguments("Franklin Gothic Book", 24, tracked + ligatures, "x n", 11)]
    [Arguments("Franklin Gothic Book", 24, tracked + figures, "x n", 10)]
    [Arguments("Franklin Gothic Book", 24, tracked + ligatures + figures, "x n", 10)]
    public async Task ARunSetByOpenTypeTables_IsDrawnAtUnhintedWidths(string font, int halfPoints, string properties, string text, int pixels)
    {
        var docx = TextEffectDocument.Build(TextEffectDocument.Paragraph(TextEffectDocument.Run(text, properties)), "", font, halfPoints / 2d);

        await Assert.That(TextEffectDocument.Lines(docx)[0].Runs[0].GlyphX![1] * 120 / 72).IsEqualTo(pixels).Within(0.01f);
    }

    // A face with no gasp table is never grid fitted, and the corpus references lay it out on its
    // rounded advances: business-plans/05's Baskerville Old Face has no entry
    [Test]
    public async Task FaceWithoutGasp_HasNoTable() =>
        await Assert.That(Face("Baskerville_Old_Face_400.ttf").NaturalWidths).IsNull();
}
