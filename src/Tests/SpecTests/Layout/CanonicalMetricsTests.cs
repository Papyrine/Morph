/// <summary>
/// Validates the backend-independent metric source for the layout engine
/// (<c>docs/layout-engine.md</c>, step 1): <see cref="FontMetricsReader"/> reading a font's
/// own <c>head</c>/<c>hhea</c> tables, and <see cref="CanonicalTextMeasurer"/> turning them into line
/// heights. The line-pitch assertions pin the reader against Word's XPS-measured numbers recorded in
/// <c>src/page_counts.md</c> ("Height model") — so the canonical model is unit-tested directly, not
/// only via full-suite pixel comparison.
/// </summary>
public class CanonicalMetricsTests
{
    static readonly string fontsDirectory = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    static FontMetrics Read(string file) =>
        FontMetricsReader.Read(Path.Combine(fontsDirectory, file))
        ?? throw new InvalidOperationException($"Could not read metrics from {file}");

    [Test]
    public async Task Reads_the_fonts_own_hhea_and_head()
    {
        var metrics = Read("Aptos_400.ttf");
        await Assert.That(metrics.UnitsPerEm).IsEqualTo(2048);
        await Assert.That(metrics.Ascender).IsEqualTo(1923);
        await Assert.That(metrics.Descender).IsEqualTo(-577);
        await Assert.That(metrics.LineGap).IsEqualTo(0);
        // Line box = ascender - descender + lineGap = 1923 + 577 + 0.
        await Assert.That(metrics.LineBoxUnits).IsEqualTo(2500);
    }

    // src/page_counts.md, Height model: "Aptos 12pt single = 14.65pt, Calibri 10.8pt single = 13.18pt"
    // — the XPS-measured Word line pitch. Reading hhea + head reproduces both to the recorded precision.
    [Test]
    public async Task Aptos_12pt_pitch_matches_Word_XPS() =>
        await Assert.That(Read("Aptos_400.ttf").LinePitchPoints(12)).IsEqualTo(14.65).Within(0.01);

    [Test]
    public async Task Calibri_10point8_pitch_matches_Word_XPS() =>
        await Assert.That(Read("Calibri_400.ttf").LinePitchPoints(10.8)).IsEqualTo(13.18).Within(0.01);

    [Test]
    public async Task Pitch_scales_linearly_with_size()
    {
        var metrics = Read("Aptos_400.ttf");
        await Assert.That(metrics.LinePitchPoints(24)).IsEqualTo(metrics.LinePitchPoints(12) * 2).Within(1e-9);
    }

    [Test]
    public async Task LineHeight_applies_words_spacing_rules()
    {
        var metrics = Read("Aptos_400.ttf");
        // ~14.648
        var single = metrics.LinePitchPoints(12);

        // Auto: single-spaced by default, scaled by the multiplier.
        await Assert.That(CanonicalTextMeasurer.LineHeightPoints(metrics, 12)).IsEqualTo(single).Within(1e-9);
        await Assert.That(CanonicalTextMeasurer.LineHeightPoints(metrics, 12, LineSpacingRule.Auto, 1.5)).IsEqualTo(single * 1.5).Within(1e-9);

        // Exactly: the explicit value wins outright.
        await Assert.That(CanonicalTextMeasurer.LineHeightPoints(metrics, 12, LineSpacingRule.Exactly, explicitPoints: 20)).IsEqualTo(20).Within(1e-9);

        // AtLeast: max(pitch, value) — value when larger, pitch when smaller.
        await Assert.That(CanonicalTextMeasurer.LineHeightPoints(metrics, 12, LineSpacingRule.AtLeast, explicitPoints: 20)).IsEqualTo(20).Within(1e-9);
        await Assert.That(CanonicalTextMeasurer.LineHeightPoints(metrics, 12, LineSpacingRule.AtLeast, explicitPoints: 10)).IsEqualTo(single).Within(1e-9);
    }

    /// <summary>
    /// A <c>lineRule="auto"</c> multiple divides its box asymmetrically, and only in one direction.
    /// Word-probed (<c>_probe_linemultiple</c>: 48pt Aptos at eight multiples, baselines read off the
    /// XPS glyph origins) — EXPANDING puts every extra point below the baseline, leaving the ascent at
    /// its natural value (measured 45.1 / 44.5 / 45.1 at 1.158 / 1.25 / 1.5 against a natural 44.5,
    /// with the descent running 13.8 → 42.6), while COMPRESSING scales the ascent with the box
    /// (26.5 / 30.7 / 36.1 / 40.3 at 0.6 / 0.7 / 0.8 / 0.9, against 44.5 × the multiple).
    /// </summary>
    [Test]
    public async Task Line_ascent_scales_only_when_the_multiple_compresses()
    {
        const double natural = 44.53;

        // Compressing takes it off the ascent too — the baseline rides up with the box.
        await Assert.That(CanonicalTextMeasurer.LineAscentPoints(natural, LineSpacingRule.Auto, 0.6)).IsEqualTo(natural * 0.6).Within(1e-9);
        await Assert.That(CanonicalTextMeasurer.LineAscentPoints(natural, LineSpacingRule.Auto, 0.8)).IsEqualTo(natural * 0.8).Within(1e-9);

        // Expanding does not — the extra space is all descent.
        await Assert.That(CanonicalTextMeasurer.LineAscentPoints(natural, LineSpacingRule.Auto, 1.0)).IsEqualTo(natural).Within(1e-9);
        await Assert.That(CanonicalTextMeasurer.LineAscentPoints(natural, LineSpacingRule.Auto, 1.5)).IsEqualTo(natural).Within(1e-9);

        // The fixture only asked about auto, so the explicit rules keep the natural ascent.
        await Assert.That(CanonicalTextMeasurer.LineAscentPoints(natural, LineSpacingRule.Exactly, 0.8)).IsEqualTo(natural).Within(1e-9);
        await Assert.That(CanonicalTextMeasurer.LineAscentPoints(natural, LineSpacingRule.AtLeast, 0.8)).IsEqualTo(natural).Within(1e-9);
    }

    // Advance widths (design units) cross-checked against an independent cmap-format-4 + hmtx parse.
    [Test]
    public async Task Reads_glyph_advances_via_cmap_and_hmtx()
    {
        var aptos = Read("Aptos_400.ttf");
        await Assert.That(aptos.AdvanceUnits('A')).IsEqualTo(1207);
        await Assert.That(aptos.AdvanceUnits('M')).IsEqualTo(1618);
        await Assert.That(aptos.AdvanceUnits('i')).IsEqualTo(489);
        await Assert.That(aptos.AdvanceUnits(' ')).IsEqualTo(416);
        await Assert.That(aptos.AdvanceUnits('W')).IsEqualTo(1827);

        var calibri = Read("Calibri_400.ttf");
        await Assert.That(calibri.AdvanceUnits('A')).IsEqualTo(1185);
        await Assert.That(calibri.AdvanceUnits(' ')).IsEqualTo(463);
    }

    [Test]
    public async Task Unmapped_codepoint_falls_back_to_notdef_advance()
    {
        var aptos = Read("Aptos_400.ttf");
        // A codepoint above the BMP that a Latin font can't cover resolves to glyph 0 (.notdef) and
        // takes its advance — the tofu box's width — rather than throwing or measuring nothing.
        await Assert.That(aptos.AdvanceUnits(0x10FFFF)).IsEqualTo(aptos.AdvanceWidths[0]);
    }

    [Test]
    public async Task Raw_advance_width_matches_an_independent_reader()
    {
        await Assert.That(CanonicalTextMeasurer.MeasureWidthRawPoints(Read("Aptos_400.ttf"), "Hello", 11)).IsEqualTo(25.3677).Within(0.001);
        await Assert.That(CanonicalTextMeasurer.MeasureWidthRawPoints(Read("Calibri_400.ttf"), "Hello", 11)).IsEqualTo(23.1763).Within(0.001);
    }

    // The em is NOT quantized: Word rounds the pen position to a device pixel but never the em, so two
    // sizes 4.8% apart in nominal width must stay 4.8% apart rather than collapsing onto one em. Rounding
    // it (the old round(size * 120/72)) put 10.5pt and 11pt both at 18px and wrapped them identically —
    // the "Ppem grain" root-caused in src/page_counts.md.
    [Test]
    public async Task The_em_is_not_quantized()
    {
        await Assert.That(CanonicalTextMeasurer.EmPixels(11)).IsEqualTo(18.3333).Within(0.001);
        await Assert.That(CanonicalTextMeasurer.EmPixels(10.5)).IsEqualTo(17.5).Within(0.001);
        await Assert.That(CanonicalTextMeasurer.EmPixels(12)).IsEqualTo(20).Within(0.001);

        // The distinction that matters: 10.5pt must measure narrower than 11pt, in the nominal ratio. A long
        // line, so the one pen-position rounding (0.6pt at 120dpi) is a small fraction of the total — on a
        // short string that single rounding is ~1% on its own and would swamp the ratio being asserted.
        var aptos = Read("Aptos_400.ttf");
        const string line = "The quick brown fox jumps over the lazy dog again and again and again";
        var narrow = CanonicalTextMeasurer.MeasureWidthPoints(aptos, line, 10.5);
        var wide = CanonicalTextMeasurer.MeasureWidthPoints(aptos, line, 11);
        await Assert.That(narrow).IsLessThan(wide);
        await Assert.That(narrow / wide).IsEqualTo(10.5 / 11.0).Within(0.005);
    }

    [Test]
    public async Task Pen_position_width_bounds_the_whole_line_rounding_error()
    {
        var aptos = Read("Aptos_400.ttf");
        const string text = "The quick brown fox jumps over the lazy dog again and again and again";

        // The pen-position measurement sits within half a device pixel (0.5px @120dpi = 0.3pt) of the
        // unrounded ideal at the same size, no matter how long the line — because the whole-line total is
        // rounded once. Per-glyph rounding over this many glyphs would drift several points and over-wrap.
        // Now that the em is unquantized the ideal is simply the nominal width at 11pt.
        var ideal = CanonicalTextMeasurer.MeasureWidthRawPoints(aptos, text, 11);
        var measured = CanonicalTextMeasurer.MeasureWidthPoints(aptos, text, 11);
        await Assert.That(Math.Abs(measured - ideal) < 0.31).IsTrue();
    }

    // Word's layout takes GPOS kerning linearly, in the same design units as the advances. The pixel
    // values are the autofit columns Word gave ten "To" set solid in Calibri with kerning on
    // (_probe_autofit, 2026-10-02, read off the border rules). A pair rule that snaps each kern and
    // rounds the pair's first glyph to a whole pixel, as Word DRAWS it, gives 166.7 and 157.9 for the
    // 11 and 10pt columns.
    [Test]
    [Arguments(12, 185.2)]
    [Arguments(11, 169.2)]
    [Arguments(10, 154.2)]
    public async Task Kerning_adds_the_pair_adjustments_linearly(double size, double wordColumnPixels)
    {
        var calibri = Read("Calibri_400.ttf");
        const string text = "ToToToToToToToToToTo";
        var kerned = CanonicalTextMeasurer.LinearPixels(calibri, text, size, kerning: calibri.KernPairs);
        var unkerned = CanonicalTextMeasurer.LinearPixels(calibri, text, size);

        await Assert.That(kerned).IsEqualTo(wordColumnPixels).Within(0.75);
        await Assert.That(unkerned - kerned).IsGreaterThan(14);
    }

    // The painters draw a kerned run at their backend's own (unkerned) advances plus the kern the
    // layout measured at each glyph, so the last glyph lands where the run's width says it does and
    // the next run on the line starts clear of the ink. The shifts are cumulative and in points.
    [Test]
    public async Task Kern_shifts_place_each_glyph_where_the_linear_measure_puts_it()
    {
        var calibri = Read("Calibri_400.ttf");
        const string text = "To the happy couple";
        var shifts = CanonicalTextMeasurer.KernShiftsPoints(calibri, calibri.KernPairs!, text, 30)!;

        await Assert.That(shifts.Length).IsEqualTo(text.Length);
        await Assert.That(shifts[0]).IsEqualTo(0);
        // "T" and "o" kern, so "o" is pulled left and everything after it carries that pull.
        await Assert.That(shifts[1]).IsLessThan(-0.5);
        for (var i = 1; i < text.Length; i++)
        {
            await Assert.That(shifts[i]).IsLessThanOrEqualTo(shifts[i - 1] + 1e-9);
        }

        // The last glyph's shift is the whole kerned-minus-unkerned difference of the text.
        var kernPixels = CanonicalTextMeasurer.LinearPixels(calibri, text, 30, kerning: calibri.KernPairs) - CanonicalTextMeasurer.LinearPixels(calibri, text, 30);
        await Assert.That(shifts[^1]).IsEqualTo(kernPixels * 72 / 120).Within(0.001);

        // A text with no adjusting pair reports nothing to shift.
        await Assert.That(CanonicalTextMeasurer.KernShiftsPoints(calibri, calibri.KernPairs!, "mmmm", 30)).IsNull();
    }

    // A painter splits a kerned run only where a pair adjusts, and never inside a surrogate pair.
    [Test]
    public async Task Kern_segments_split_only_where_a_pair_adjusts()
    {
        var text = "ab\U0001F600cd";
        var shifts = new double[]
        {
            0,
            0,
            0,
            0,
            -1,
            -1
        };

        await Assert.That(CanonicalTextMeasurer.KernSegmentEnd(text, shifts, 0)).IsEqualTo(4);
        await Assert.That(CanonicalTextMeasurer.KernSegmentEnd(text, shifts, 4)).IsEqualTo(6);

        var pairFirst = "\U0001F600a";
        await Assert.That(CanonicalTextMeasurer.KernSegmentEnd(pairFirst, [0, 0, -1], 0)).IsEqualTo(2);
    }

    [Test]
    public async Task Wraps_greedily_at_the_measure()
    {
        var aptos = Read("Aptos_400.ttf");
        const string text = "The quick brown fox jumps over the lazy dog again and again";
        var lines = CanonicalTextMeasurer.WrapLines(aptos, text, 11, 80);

        await Assert.That(lines.Count > 1).IsTrue();
        // Every multi-word line stays within the measure (a lone over-wide word may overflow).
        foreach (var line in lines.Where(_ => _.Contains(' ')))
        {
            await Assert.That(CanonicalTextMeasurer.MeasureWidthPoints(aptos, line, 11) <= 80).IsTrue();
        }

        // Wrapping only inserts breaks at existing spaces — the words are preserved.
        await Assert.That(string.Join(' ', lines)).IsEqualTo(text);
    }

    [Test]
    public async Task Reader_returns_null_for_non_font_bytes()
    {
        using var stream = new MemoryStream([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]);
        await Assert.That(FontMetricsReader.Read(stream)).IsNull();
    }
}
