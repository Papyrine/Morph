/// <summary>
/// The single canonical text measurer for the layout engine (<c>docs/layout-engine.md</c>):
/// given a font's OpenType <see cref="FontMetrics"/>, it computes layout measurements with no backend
/// font library involved, so every backend paginates from identical numbers rather than from
/// SkiaSharp / SixLabors.Fonts / PdfSharp metrics that diverge (the root cause of the page-count
/// knife-edges in <c>src/page_counts.md</c>).
/// </summary>
sealed class CanonicalTextMeasurer
{
    /// <summary>
    /// The laid-out height of one line at <paramref name="sizePoints"/> under Word's line-spacing rule.
    /// <see cref="LineSpacingRule.Auto"/> multiplies the single-spaced hhea pitch;
    /// <see cref="LineSpacingRule.Exactly"/> forces the value; <see cref="LineSpacingRule.AtLeast"/>
    /// takes the larger of the pitch and the value — computed from the canonical
    /// <see cref="FontMetrics"/> rather than a backend font object.
    /// </summary>
    public static double LineHeightPoints(
        FontMetrics metrics,
        double sizePoints,
        LineSpacingRule rule = LineSpacingRule.Auto,
        double multiplier = 1.0,
        double explicitPoints = 0) =>
        LineHeightPoints(metrics.LinePitchPoints(sizePoints), rule, multiplier, explicitPoints);

    /// <summary>
    /// Applies Word's line-spacing rule to an already-computed single-spaced pitch — used when a line
    /// mixes fonts and its pitch is the largest of its runs' hhea boxes rather than one font's pitch.
    /// </summary>
    public static double LineHeightPoints(
        double singleSpacedPitchPoints,
        LineSpacingRule rule = LineSpacingRule.Auto,
        double multiplier = 1.0,
        double explicitPoints = 0) =>
        rule switch
        {
            LineSpacingRule.Exactly => explicitPoints,
            LineSpacingRule.AtLeast => Math.Max(singleSpacedPitchPoints, explicitPoints),
            _ => singleSpacedPitchPoints * multiplier
        };

    /// <summary>
    /// A <c>lineRule="auto"</c> line on a document grid (<c>w:docGrid</c>): its natural pitch rounded up
    /// to whole grid pitches, or its multiple of one grid pitch where that is more, with the text centred in
    /// the box by its natural pitch.
    /// Word-probed (2026-10-21, <c>_probe_grid_lines720</c> / <c>_probe_grid_lines500</c>, baselines from
    /// the XPS): at a 36pt grid 12pt and 30pt Arial take one pitch, 40pt two and 72pt three, and at a 25pt
    /// grid 30pt and 40pt take two and 72pt four; 1.5 and 2 lines take 54 and 72pt at 36pt and 37.5pt at
    /// 25pt; every baseline lands within 0.15pt of the natural ascent plus half the box's slack. An exact
    /// line ignores the grid, and the grid sets heights only — lines stack from wherever the block before
    /// them ended rather than from grid lines fixed on the page.
    /// <para>So a multiple adds nothing to text that takes as many grid lines already (Word 16's XPS,
    /// 2026-12-27, Arial at 12, 24, 36 and 48pt on grids of 15.6, 18 and 36pt, at multiples of 0.5 to 4): 24pt
    /// on a 15.6pt grid is two of its lines, 31.2pt, at every multiple up to 2, then 39 at 2.5 and 46.8 at 3,
    /// and 48pt is four at them all. Nor is a line shorter than the grid lines its text takes: 12pt at 0.8 is
    /// one.</para>
    /// </summary>
    public static (double Height, double AscentShift) GridLine(double naturalPitchPoints, double gridPitchPoints, double multiplier)
    {
        var cells = Math.Max(1, Math.Ceiling(naturalPitchPoints / gridPitchPoints - 1e-6));
        var height = Math.Max(cells, multiplier) * gridPitchPoints;
        return (height, (height - naturalPitchPoints) / 2);
    }

    /// <summary>
    /// Where the baseline sits inside a <c>lineRule="auto"</c> (multiple) line box. The box itself is
    /// always the natural pitch times the multiple — <see cref="LineHeightPoints(double,LineSpacingRule,double,double)"/>
    /// — but the two directions divide it differently, and Word-probed
    /// (<c>_probe_linemultiple</c>: 48pt Aptos at multiples 0.6/0.7/0.8/0.9/1.0/1.158/1.25/1.5,
    /// baselines read from the XPS glyph origins):
    ///
    /// <list type="bullet">
    /// <item>EXPANDING (multiple &gt; 1) leaves the ascent alone and puts every extra point BELOW the
    /// baseline — measured ascents 45.1 / 44.5 / 45.1 against a natural 44.5, while the descent runs
    /// 13.8 → 22.8 → 28.2 → 42.6.</item>
    /// <item>COMPRESSING (multiple &lt; 1) scales the whole box, ascent included — measured 26.5 / 30.7 /
    /// 36.1 / 40.3 against 44.5 × the multiple = 26.7 / 31.2 / 35.6 / 40.1.</item>
    /// </list>
    ///
    /// Keeping the natural ascent in both directions leaves
    /// compressed text sitting too low in its own box by <c>ascent × (1 − multiple)</c>: 9.2pt on
    /// business-plans/13's 0.8× title, and exactly the 19px its cover title measured low.
    ///
    /// The <c>exactly</c> and <c>atLeast</c> splits are settled by the four-magnitude fixtures
    /// themselves (12/18/24/36pt against Word's references, band starts within 1px at every step):
    ///
    /// <list type="bullet">
    /// <item>EXACT hard-sets the baseline at 80% of the declared box, whatever the font's natural
    /// ascent — the same rule LibreOffice implements for Word compatibility
    /// (<c>itrform2.cxx</c>). Keeping the natural ascent left every taller-than-natural exact box
    /// with its ink riding high: <c>line_spacing_exactly</c>'s band gaps ran 42/54/67px against
    /// Word's 51/65/87, and the 0.8 rule predicts 51.7/64.2/86.7.</item>
    /// <item>AT-LEAST, once the declared box governs, anchors the ink at the BOTTOM: the extra
    /// space goes entirely above the text, so the ascent grows by the full box excess.
    /// <c>line_spacing_at_least</c>'s gaps predict 54.1/66.7/91.7px against Word's 55/66/92,
    /// where the natural-ascent model gave 47/55/66.</item>
    /// </list>
    /// </summary>
    public static double LineAscentPoints(
        double naturalAscentPoints,
        LineSpacingRule rule,
        double multiplier,
        double explicitPoints = 0,
        double naturalPitchPoints = 0)
    {
        if (rule == LineSpacingRule.Exactly &&
            explicitPoints > 0)
        {
            return explicitPoints * 0.8;
        }

        if (rule == LineSpacingRule.AtLeast &&
            explicitPoints > naturalPitchPoints &&
            naturalPitchPoints > 0)
        {
            return naturalAscentPoints + (explicitPoints - naturalPitchPoints);
        }

        if (rule == LineSpacingRule.Auto &&
            multiplier < 1)
        {
            return naturalAscentPoints * multiplier;
        }

        return naturalAscentPoints;
    }

    // The reference rasterizer runs at 120 dpi — the 125%-scaled display the XPS baselines were
    // measured on. It is the grid the pen position rounds onto; the em itself is not rounded (EmPixels).
    internal const double ReferenceDpi = 120.0;

    /// <summary>
    /// The device-pixel em size text lays out at, <c>sizePoints * 120/72</c> — deliberately NOT rounded.
    ///
    /// <para>A run of one repeated glyph shows Word's advances landing on whole device pixels while
    /// their *mean* tracks the plain fractional advance (<c>src/page_counts.md</c>, "Ppem grain
    /// root-caused"), so the unrounded em is the model that fits. A rounded em buckets 10.5pt and 11pt
    /// onto the same 18px and makes the width error jump ~4% between adjacent point sizes, which wraps
    /// 10 / 10.5pt documents early. The quantization that remains is <see cref="PixelsToPoints"/>
    /// rounding the accumulated pen position once per line, and it places things only: whether a word
    /// fits is tested on the unrounded total.</para>
    ///
    /// <para>Word DRAWS on a rounded em — its XPS output declares 7.8pt (13px) for 8pt Calibri, with
    /// whole-pixel glyph advances on that grid — but it does not LAY OUT on it. Probed 2026-10-02 by
    /// stepping a right indent one pixel at a time: a line's last word wraps exactly where the linear
    /// width (the <c>hmtx</c> advance at the size as authored, plus GPOS kerning scaled the same way)
    /// passes the measure, on 76 of 76 thresholds across Calibri, Arial, Aptos and Times New Roman at
    /// 10/11/12pt in compatibility modes 12 and 15, and an autofit column sizes to the same linear
    /// width (990 tables). The glyph positions in the XPS are presentation and say nothing about
    /// where a line breaks: per-glyph tables memoizing them measure those sentences 1.6% under to 4.2%
    /// over. The numbers are in <c>docs/layout-engine.md</c>, "The crux".</para>
    /// </summary>
    public static double EmPixels(double sizePoints) =>
        sizePoints * ReferenceDpi / 72.0;

    /// <summary>
    /// The size Word DRAWS glyphs of <paramref name="sizePoints"/> at: the em in whole pixels of its 120-dpi
    /// grid (<see cref="DrawnPixels"/>), and what the way back to points adds from 26 pixels up. Read off the
    /// em sizes its XPS declares (2026-11-08, the <c>_probe_kerndraw_*</c> fixtures and four templates): 10pt
    /// at 10.2, 11pt at 10.8, 13pt at 13.2, 14pt at 13.8, 20pt at 19.825, 4pt at 4.2, and 9 and 12pt as
    /// written. Word adds a 40th of a point from 26 pixels (15.5pt) and one more every 55 pixels: 24pt is at
    /// 24.025, 60pt at 60.05, 90pt at 90.075, in modes 12 and 15 alike (every size from 1 to 190 pixels,
    /// 2026-12-28). It is the size of the glyphs' outlines only — where each stands comes from the pen
    /// (<see cref="PlacedRun.GlyphX"/>), and the line was laid out on the size as written.
    /// </summary>
    public static double DrawnEmPoints(double sizePoints)
    {
        var pixels = DrawnPixels(sizePoints);
        return pixels * 72.0 / ReferenceDpi + (pixels + 29) / 55 / 40.0;
    }

    /// <summary>
    /// The em <paramref name="sizePoints"/> is drawn at, in whole pixels of Word's 120-dpi grid. Never under one.
    /// </summary>
    public static int DrawnPixels(double sizePoints) =>
        Math.Max(1, (int) Math.Round(sizePoints * ReferenceDpi / 72.0, MidpointRounding.AwayFromZero));

    /// <summary>
    /// How far <paramref name="text"/> advances in design units, unkerned. Added up over the characters of
    /// a text as the reader sees them (its text elements), it is that of the whole.
    /// </summary>
    public static long AdvanceUnits(FontMetrics metrics, CharSpan text)
    {
        long units = 0;
        if (metrics.Compositions != null &&
            metrics.Compose(text.ToString()) is { } composed)
        {
            foreach (var glyph in composed)
            {
                units += metrics.GlyphAdvanceUnits(glyph);
            }

            return units;
        }

        foreach (var rune in text.EnumerateRunes())
        {
            units += metrics.AdvanceUnits(rune.Value);
        }

        return units;
    }

    /// <summary>
    /// The device pixels (unrounded) that <paramref name="text"/> advances at the reference ppem. This
    /// is the accumulator for pen-position rounding: summing it across runs of different fonts/sizes on
    /// one line and quantizing once with <see cref="PixelsToPoints"/> keeps a mixed-font line on the
    /// linear track, exactly as a single-font line stays on it. <paramref name="fontWidthScale"/> is the
    /// per-conversion widening (<c>PdfExportOptions</c>/<c>ImageExportOptions.FontWidthScale</c>), applied
    /// linearly before quantization — the same knob <c>RenderContextBase</c> carries.
    ///
    /// <para>With <paramref name="kerning"/> the font's pair adjustments are added in the same design
    /// units and scaled with the advances, which is how Word's layout takes them. Probed 2026-10-02:
    /// the wrap threshold of a kerned sentence sits at <c>ceil</c> of exactly this width (Calibri and
    /// Aptos at three sizes each), and ten <c>To</c> set solid make autofit columns of 185.2, 169.2 and
    /// 154.2px at 12, 11 and 10pt Calibri where this gives 185.2, 169.7 and 154.3. Word DRAWS a kerned
    /// pair with the kern snapped to 1/16px and the first glyph rounded to a whole pixel (XPS: 24pt
    /// <c>Ta</c> draws T at 17.000px from an unkerned 20.042), but as a layout width that gives 185.5,
    /// 166.7 and 157.9 for those columns and puts an Aptos line of 22 kerned pairs 4.3px narrow.</para>
    ///
    /// <para>The glyphs <paramref name="features"/> make of the text are substituted first and each is
    /// measured by its own advance and kerned as itself, as Word's layout measures them in compatibility
    /// mode 15: twenty 24pt Calibri <c>f</c>s set as ten <c>ff</c> ligatures move the measure at which a
    /// following word fits from 169pt to 165pt (<c>_probe_liga</c>, 2026-10-30), and twenty old-style
    /// proportional figures from 269.5pt to 264.5 (<see cref="GlyphFeatures"/>).</para>
    /// </summary>
    public static double LinearPixels(FontMetrics metrics, string text, double sizePoints, double fontWidthScale = 1.0, PairKerning? kerning = null, GlyphFeatures features = default)
    {
        long units;
        if (metrics.Substitute(text, features) is { } glyphs)
        {
            units = glyphs.Sum(_ => (long) metrics.GlyphAdvanceUnits(_.Glyph));
            for (var index = 1; index < glyphs.Count && kerning != null; index++)
            {
                units += kerning.KernUnits(glyphs[index - 1].Glyph, glyphs[index].Glyph);
            }
        }
        else
        {
            units = AdvanceUnits(metrics, text);
            if (kerning != null)
            {
                units += KernUnits(metrics, kerning, text);
            }
        }

        return PixelsFromUnits(metrics, units, sizePoints, fontWidthScale);
    }

    /// <summary>The device pixels (unrounded) that an advance of <paramref name="units"/> design units is.</summary>
    public static double PixelsFromUnits(FontMetrics metrics, long units, double sizePoints, double fontWidthScale) =>
        (double) units / metrics.UnitsPerEm * EmPixels(sizePoints) * fontWidthScale;

    // The pair adjustments between each glyph of the text and the next, in design units.
    static long KernUnits(FontMetrics metrics, PairKerning kerning, string text)
    {
        long units = 0;
        var previousGlyph = (ushort) 0;
        var havePrevious = false;
        foreach (var rune in text.EnumerateRunes())
        {
            var glyph = metrics.GlyphId(rune.Value);
            if (havePrevious)
            {
                units += kerning.KernUnits(previousGlyph, glyph);
            }

            previousGlyph = glyph;
            havePrevious = true;
        }

        return units;
    }

    /// <summary>
    /// What two pieces of text measured separately (<see cref="LinearPixels"/>) come to more than their
    /// widths when they are set together, in the same device pixels: the pair adjustment between the last
    /// glyph of <paramref name="before"/> and the first of <paramref name="after"/>. Word's layout counts a pair across
    /// a space like any other: probed 2026-10-02 on autofit columns (<c>_probe_spacekern</c>), twenty
    /// <c>A</c> set a space apart make a 331.4px column in 12pt Arial, whose <c>A</c>+space and
    /// space+<c>A</c> pairs are −113 units each, against 372.4px with kerning off; Times New Roman and
    /// Avenir Next LT Pro agree. Zero when the font carries no pair for them.
    /// </summary>
    public static double PixelsBetween(FontMetrics metrics, PairKerning? kerning, GlyphFeatures features, string before, string after, double sizePoints, double fontWidthScale = 1.0)
    {
        if (before.Length == 0 ||
            after.Length == 0)
        {
            return 0;
        }

        // The glyphs at the join are those the two texts make together: a font can draw one among its
        // neighbours otherwise than alone, or the two as one.
        if (metrics.Substitute(before + after, features) != null)
        {
            return LinearPixels(metrics, before + after, sizePoints, fontWidthScale, kerning, features) -
                   LinearPixels(metrics, before, sizePoints, fontWidthScale, kerning, features) -
                   LinearPixels(metrics, after, sizePoints, fontWidthScale, kerning, features);
        }

        if (kerning == null)
        {
            return 0;
        }

        var last = default(Rune);
        foreach (var rune in before.EnumerateRunes())
        {
            last = rune;
        }

        var first = default(Rune);
        foreach (var rune in after.EnumerateRunes())
        {
            first = rune;
            break;
        }

        var units = kerning.KernUnits(metrics.GlyphId(last.Value), metrics.GlyphId(first.Value));
        return (double) units / metrics.UnitsPerEm * EmPixels(sizePoints) * fontWidthScale;
    }

    /// <summary>
    /// The kern each glyph of <paramref name="text"/> carries, in points: at index <c>i</c> (a UTF-16
    /// index into the text) the sum of the pair adjustments between the glyphs before it, so a painter
    /// that draws at its backend's own advances adds it to each glyph's pen and the ink is kerned as
    /// the line was measured by <see cref="LinearPixels"/>. A backend that draws a run at unkerned
    /// advances draws it wider than it was measured, and the run after it on the line starts inside
    /// the ink — wedding/03's 30pt title lost 5px that way. Null when no pair of the text adjusts.
    /// </summary>
    public static double[]? KernShiftsPoints(FontMetrics metrics, PairKerning kerning, string text, double sizePoints, double fontWidthScale = 1.0)
    {
        if (text.Length < 2)
        {
            return null;
        }

        var shifts = new double[text.Length];
        long units = 0;
        var any = false;
        var previousGlyph = (ushort) 0;
        var havePrevious = false;
        var index = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            var glyph = metrics.GlyphId(rune.Value);
            if (havePrevious)
            {
                var pair = kerning.KernUnits(previousGlyph, glyph);
                units += pair;
                any |= pair != 0;
            }

            shifts[index] = (double) units / metrics.UnitsPerEm * sizePoints * fontWidthScale;
            index += rune.Utf16SequenceLength;
            previousGlyph = glyph;
            havePrevious = true;
        }

        if (!any)
        {
            return null;
        }

        return shifts;
    }

    /// <summary>
    /// The end (exclusive) of the stretch of <paramref name="text"/> from <paramref name="start"/> whose
    /// glyphs all carry the kern of the glyph at <paramref name="start"/> in <paramref name="shifts"/>
    /// (from <see cref="KernShiftsPoints"/>), so a painter draws each stretch as one string at one pen and
    /// splits only where a pair adjusts. A surrogate pair is never split.
    /// </summary>
    public static int KernSegmentEnd(string text, double[] shifts, int start)
    {
        var shift = shifts[start];
        var end = start;
        while (end < text.Length)
        {
            var length = char.IsHighSurrogate(text[end]) &&
                         end + 1 < text.Length
                ? 2
                : 1;
            if (end > start &&
                shifts[end] != shift)
            {
                break;
            }

            end += length;
        }

        return end;
    }

    /// <summary>Quantizes an accumulated linear-pixel total to points — the pen position rounded once.</summary>
    public static double PixelsToPoints(double pixels) =>
        Math.Round(pixels, MidpointRounding.AwayFromZero) * 72.0 / ReferenceDpi;

    /// <summary>The reference device pixels a fixed point width occupies — the inverse of
    /// <see cref="PixelsToPoints"/>, for placing an unbreakable box (an inline image) on the pixel track.</summary>
    public static double PixelsFromPoints(double points) =>
        points * ReferenceDpi / 72.0;

    /// <summary>
    /// The unrounded advance width of <paramref name="text"/> in points: <c>Σ advanceUnits * size /
    /// unitsPerEm</c>. Used to check the <c>cmap</c>/<c>hmtx</c> pipeline against an independent reader;
    /// the wrap-driving measurement is the pixel-quantized <see cref="MeasureWidthPoints"/>.
    /// </summary>
    public static double MeasureWidthRawPoints(FontMetrics metrics, string text, double sizePoints) =>
        (double) AdvanceUnits(metrics, text) / metrics.UnitsPerEm * sizePoints;

    /// <summary>
    /// The advance width of <paramref name="text"/> in points that drives line breaking, matching
    /// Word's GDI/DirectWrite layout. The pen advances along the design-unit total, and the drawn
    /// position quantizes to an integer device pixel at the reference ppem — so the LINE total tracks
    /// the nominal-linear ideal to within half a pixel (<c>src/page_counts.md</c>, advance model),
    /// which is exactly the "inter-word spaces are elastic upward" behaviour: the flex is spread
    /// across the run rather than snapped per glyph. Rounding each glyph independently instead would
    /// accumulate upward and over-wrap long lines. A per-font upward factor (Aptos 1.0125×, Times New
    /// Roman 1.0213×, most others ≈ 1) was measured and ruled out empirically — a wash applied to
    /// spaces only, a regression applied whole-advance (<c>src/page_counts.md</c>) — so it stays
    /// unmodelled by choice.
    /// </summary>
    public static double MeasureWidthPoints(FontMetrics metrics, string text, double sizePoints, double fontWidthScale = 1.0, PairKerning? kerning = null, GlyphFeatures features = default) =>
        PixelsToPoints(LinearPixels(metrics, text, sizePoints, fontWidthScale, kerning, features));

    /// <summary>
    /// Greedy word wrap: breaks <paramref name="text"/> into lines that each fit within
    /// <paramref name="maxWidthPoints"/>, breaking at spaces, after a dash (see
    /// <see cref="SplitAfterDashes"/>) and at explicit <c>\n</c>. Returns one entry per line. A single
    /// word wider than the measure occupies its own line — Word overflows rather than splitting a word
    /// with no break opportunity in it.
    /// </summary>
    public static List<string> WrapLines(FontMetrics metrics, string text, double sizePoints, double maxWidthPoints)
    {
        var lines = new List<string>();
        var spacePixels = LinearPixels(metrics, " ", sizePoints);
        foreach (var segment in text.Split('\n'))
        {
            var current = new StringBuilder();
            double linePixels = 0;
            var afterSpace = false;
            foreach (var word in segment.Split(' '))
            {
                foreach (var chunk in SplitAfterDashes(word))
                {
                    var chunkPixels = LinearPixels(metrics, chunk, sizePoints);

                    // A hyphen break carries no space, so only a chunk that opens a space-delimited word
                    // pays the gap — this is what keeps "E2E-" and "FinalisedActions-" adjacent.
                    var gapPixels = afterSpace ? spacePixels : 0;
                    if (current.Length == 0)
                    {
                        current.Append(chunk);
                        linePixels = chunkPixels;
                    }
                    // Measure the whole candidate line on its cumulative linear pixels, unrounded: Word
                    // wraps where that width passes the measure (CanonicalParagraphMeasurer.LinearPoints).
                    else if ((linePixels + gapPixels + chunkPixels) * 72.0 / ReferenceDpi <= maxWidthPoints)
                    {
                        if (afterSpace)
                        {
                            current.Append(' ');
                        }

                        current.Append(chunk);
                        linePixels += gapPixels + chunkPixels;
                    }
                    else
                    {
                        lines.Add(current.ToString());
                        current.Clear().Append(chunk);
                        linePixels = chunkPixels;
                    }

                    afterSpace = false;
                }

                afterSpace = true;
            }

            lines.Add(current.ToString());
        }

        return lines;
    }

    /// <summary>
    /// Splits a word after each run of dashes, so "E2E-FinalisedActions-44b577b2" yields "E2E-",
    /// "FinalisedActions-", "44b577b2". A word holding no dash yields itself.
    /// </summary>
    /// <remarks>
    /// Word treats a dash as a line-break opportunity and the break falls AFTER it, so the dash stays on
    /// the upper line. Probed by squeezing a token in an autofit table's first column against a second
    /// column long enough to take every spare point, and comparing that width against the same token's
    /// natural single-line width (<c>_probe_hyphen</c>, 10 cases, natural → squeezed in points):
    /// <list type="bullet">
    /// <item>breaks — <c>well-known-example-string</c> 128.05 → 78.95, <c>2024-2025-2026-2027</c>
    /// 104.55 → 61.45, en dash U+2013 119.45 → 83.30, em dash U+2014 132.95 → 88.00</item>
    /// <item>does not — a solid 29-character word (128.10, unmoved), a slash-separated one (143.35), and
    /// the NON-BREAKING hyphen U+2011 (116.85), which is the control proving the effect is the character
    /// and not the length</item>
    /// </list>
    /// Two edges settle where the break sits. A LEADING dash breaks: <c>-Supercalifragilisticexpial</c>
    /// went 118.10 → 115.70, and that 2.40pt is exactly the hyphen's own advance — Word put the lone dash
    /// on the upper line and the rest below, so no leading exemption belongs here. A TRAILING dash needs no
    /// exemption either: breaking after it leaves the whole word above and nothing below, which measures as
    /// unbreakable (118.10, unmoved) on its own.
    /// <para>
    /// A RUN of dashes breaks only after its last character, so "A--B" yields "A--" and "B" rather than
    /// stranding a dash at the head of a line. The probe cannot separate that from breaking after the
    /// first (both give the same minimum), so it is chosen for the rendering rather than measured.
    /// </para>
    /// </remarks>
    public static IEnumerable<string> SplitAfterDashes(string word)
    {
        var start = 0;
        for (var i = 0; i < word.Length - 1; i++)
        {
            if (IsDash(word[i]) &&
                !IsDash(word[i + 1]))
            {
                yield return word[start..(i + 1)];
                start = i + 1;
            }
        }

        yield return word[start..];
    }

    // U+2011 NON-BREAKING HYPHEN is deliberately absent — that is the whole point of the character, and
    // the probe confirms Word does not break at one.
    static bool IsDash(char character) =>
        character is '-' or '–' or '—';
}
