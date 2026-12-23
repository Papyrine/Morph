/// <summary>
/// How far <c>w:kern</c> moves a line, face by face, against how far it moves it in Word 16: the difference
/// between where the text ends with kerning off and on, at 24pt with ligatures off (Range.Information,
/// 2026-12-24). Word draws on a grid of 0.6pt, and no reading here is off by more than that.
/// </summary>
public class PairKerningTests
{
    // Nothing but a kern table, a space's pairs included.
    [Test]
    [Arguments("Garamond", "AVAVAVAVAVAVAVAVAVAV", -48.6)]
    [Arguments("Rockwell", "AVAVAVAVAVAVAVAVAVAV", -27.6)]
    [Arguments("Gill Sans MT", "P.P.P.P.P.P.P.P.P.P.", -36)]
    [Arguments("Gill Sans MT", "A A A A A A A A A A A ", -24)]
    [Arguments("Franklin Gothic Book", "AVAVAVAVAVAVAVAVAVAV", -18.6)]
    [Arguments("Franklin Gothic Book", "11111111111111111111", -8.4)]
    [Arguments("Franklin Gothic Medium", "AVAVAVAVAVAVAVAVAVAV", -16.8)]
    // A GPOS table too, that kerns other scripts or none.
    [Arguments("Tahoma", "AVAVAVAVAVAVAVAVAVAV", -12.6)]
    [Arguments("Tahoma", "ToToToToToToToToToTo", -24.6)]
    [Arguments("Microsoft YaHei", "AVAVAVAVAVAVAVAVAVAV", -28.2)]
    [Arguments("Microsoft YaHei", "ToToToToToToToToToTo", -27)]
    public async Task A_font_whose_GPOS_does_not_kern_the_script_is_kerned_by_its_kern_table(string family, string text, double word) =>
        await Holds(family, text, word);

    // Segoe UI's kern table has -27 units for the one and 68 for the other.
    [Test]
    [Arguments("AtAtAtAtAtAt")]
    [Arguments("A,A,A,A,A,A,")]
    public async Task A_kern_table_beside_GPOS_kerning_is_ignored(string text) =>
        await Holds("Segoe UI", text, 0);

    // 5,739 pairs, whose 34,448 bytes a signed sixteen-bit length does not hold. Word kerns Segoe UI Semibold
    // Italic, whose GPOS is the same and whose table is 31,268 bytes.
    [Test]
    [Arguments("AVAVAVAVAVAVAVAVAVAV")]
    [Arguments("ToToToToToToToToToTo")]
    public async Task A_kern_table_past_32_KB_is_ignored(string text) =>
        await Holds("Segoe UI", text, 0, italic: true);

    // An exact pair of zero takes the pair out of the classes after it, which have 60, 40 and -40 for these.
    [Test]
    [Arguments("PYPYPYPYPYPYPYPYPYPY", 1.2)]
    [Arguments("KWKWKWKWKWKWKWKWKWKW", 1.2)]
    [Arguments("SJSJSJSJSJSJSJSJSJSJ", 0)]
    public async Task A_pair_of_zero_is_an_answer(string text, double word) =>
        await Holds("Bahnschrift", text, word);

    // Aptos keeps the pairs of each script in a lookup of its own, and Calibri has -160 for the quote and
    // comma among its Hebrew ones.
    [Test]
    [Arguments("Aptos", "У.У.У.У.У.У.У.У.У.У.", -27.6)]
    [Arguments("Aptos", "Ρ.Ρ.Ρ.Ρ.Ρ.Ρ.Ρ.Ρ.Ρ.Ρ.", -34.2)]
    [Arguments("Aptos", "P.P.P.P.P.P.P.P.P.P.", -33)]
    [Arguments("Calibri", "\",\",\",\",\",\",\",\",\",\",", 0)]
    [Arguments("Calibri", "ToToToToToToToToToTo", -21.6)]
    public async Task A_script_is_kerned_by_its_own_lookups(string family, string text, double word) =>
        await Holds(family, text, word);

    static async Task Holds(string family, string text, double word, bool italic = false)
    {
        const double pointsPerPixel = 72 / 120d;
        var metrics = LayoutTestFonts.Resolve(family, bold: false, italic)!;
        var moved = CanonicalTextMeasurer.LinearPixels(metrics, text, 24, kerning: metrics.KernPairs) -
                    CanonicalTextMeasurer.LinearPixels(metrics, text, 24);

        await Assert.That(moved * pointsPerPixel).IsEqualTo(word).Within(pointsPerPixel);
    }
}
