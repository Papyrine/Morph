/// <summary>
/// Backend-independent font metrics read straight from a font file's OpenType tables, so the
/// layout engine can measure line heights (and, later, glyph advances) without consulting
/// SkiaSharp / SixLabors.Fonts / PdfSharp. This is the single canonical metric source the layout
/// engine is built on — see <c>docs/layout-engine.md</c>. Divergent per-backend metrics
/// are the root cause of the page-count knife-edges (<c>src/page_counts.md</c>); reading the numbers
/// once, here, is how every backend is made to paginate identically.
///
/// <para>Raw values are in font design units; divide by <see cref="UnitsPerEm"/> and multiply by the
/// point size to convert to points.</para>
/// </summary>
sealed record FontMetrics
{
    /// <summary><c>head.unitsPerEm</c> — the design grid the other values are expressed in (commonly 2048 or 1000).</summary>
    public required int UnitsPerEm { get; init; }

    /// <summary><c>hhea.ascender</c> — distance the font rises above the baseline (positive).</summary>
    public required int Ascender { get; init; }

    /// <summary><c>hhea.descender</c> — distance the font drops below the baseline (negative in the font).</summary>
    public required int Descender { get; init; }

    /// <summary><c>hhea.lineGap</c> — the font's recommended extra leading between lines.</summary>
    public required int LineGap { get; init; }

    /// <summary>
    /// The single-spaced line box in design units — Word's rule, settled by two Word probes
    /// (<c>src/page_counts.md</c>, "Height model"): a font that sets USE_TYPO_METRICS takes the
    /// typographic box (<c>sTypoAscender − sTypoDescender + sTypoLineGap</c>); any other OS/2-bearing
    /// font takes the GDI cell — <c>usWinAscent + usWinDescent</c> plus the external leading
    /// <c>max(0, hheaGap − (winTotal − (hheaAsc − hheaDesc)))</c>. The original hhea-box model was
    /// XPS-validated only on fonts where all three coincide (Aptos's typo box and Calibri's win cell
    /// both equal their hhea boxes); Baskerville Old Face split them — hhea 1.0000 em, GDI 1.1406 em —
    /// and Word measured 14.64/17.76 pt at 13 pt single/×1.2, the GDI numbers, leaving business-plans/05
    /// compressed ~2.2 pt per line under the hhea model. Falls back to the hhea box for a font with no
    /// <c>OS/2</c> table.
    /// </summary>
    public int LineBoxUnits => FaceBoxUnits + 2 * EastAsianLeadingUnits;

    // The box the face's own tables give, before the East Asian leading.
    int FaceBoxUnits
    {
        get
        {
            if (UseTypoMetrics)
            {
                return TypoAscender - TypoDescender + TypoLineGap;
            }

            if (WinAscent > 0)
            {
                var winTotal = WinAscent + WinDescent;
                // The line of an East Asian face holds none of the face's own leading. Yu Gothic asks for
                // half an em, and a line of it is 1.675 em deep, 1.3 times its cell of 1.287; SimSun's gap
                // of 0.14 em is not in its 1.3 either (Word 16, 2026-12-23).
                if (EastAsian)
                {
                    return winTotal;
                }

                return winTotal + Math.Max(0, LineGap - (winTotal - (Ascender - Descender)));
            }

            return Ascender - Descender + LineGap;
        }
    }

    /// <summary>
    /// <c>OS/2.ulCodePageRange1</c> names an East Asian code page (bits 17 to 21: JIS, simplified
    /// Chinese, Korean Wansung, traditional Chinese, Korean Johab). Word sets a line of such a face
    /// in a box 1.3 times the face's own, with the extra shared evenly above and below the text —
    /// whatever the text is, Latin included, which is how a template whose theme names Microsoft
    /// YaHei for its headings gets them. Word-probed 2026-10-11 (<c>_probe_eaheight</c>, on two base
    /// documents): eleven faces at 24 and 48pt, three lines each at the top of a page. The single
    /// pitch came to 1.3 × the face's box on every one — Microsoft YaHei 1.7133 em for a box of
    /// 1.3198, its UI cut 1.6510 for 1.2700, MS Gothic, Batang and SimSun 1.3004 for 1.0000,
    /// Microsoft GothicNeo 1.5573 for 1.1968, Malgun Gothic 1.7263 for 1.3301 — against Arial's
    /// 1.1513 for 1.1499 on the same pages. The first baseline sat half the extra lower than the
    /// face's own (YaHei 24pt at 51px on the 120-dpi grid: its 43, and 8 of the 15.8 extra), and a
    /// 1.5 multiple stacked on top of the 1.3 box and left that baseline where it was.
    /// </summary>
    public bool EastAsian { get; init; }

    // Half of the extra 0.3 of the face's box: what an East Asian face's line carries above its
    // text, and again below it.
    int EastAsianLeadingUnits
    {
        get
        {
            if (EastAsian)
            {
                return (int) Math.Round(FaceBoxUnits * 0.15, MidpointRounding.AwayFromZero);
            }

            return 0;
        }
    }

    /// <summary>The single-spaced line pitch in points at <paramref name="sizePoints"/>.</summary>
    public double LinePitchPoints(double sizePoints) => (double) LineBoxUnits / UnitsPerEm * sizePoints;

    /// <summary>
    /// The hinted ascent and descent GDI reports at each ppem, from the font's <c>VDMX</c> table
    /// (<see cref="FontMetricsReader"/> says which group); null when the font has none, and GDI then
    /// scales <see cref="WinAscent"/> and <see cref="WinDescent"/>.
    /// </summary>
    public IReadOnlyDictionary<int, (int Ascent, int Descent)>? PixelExtents { get; init; }

    /// <summary>
    /// The pixels Word adds to a glyph's rounded advance when it draws it, by ppem and codepoint
    /// (<c>NaturalWidths</c>); null for a face the table does not hold.
    /// </summary>
    public NaturalWidths.Face? NaturalWidths { get; init; }

    /// <summary>
    /// What GDI's <c>GetTextMetrics</c> reports for the face at <paramref name="ppem"/> pixels to the
    /// em: <c>tmHeight</c> (ascent plus descent, each a whole pixel) and <c>tmExternalLeading</c>.
    /// The ascent and descent are the <c>VDMX</c> group's where it has the ppem, otherwise
    /// <c>usWinAscent</c> and <c>usWinDescent</c> scaled and rounded each on its own; the external
    /// leading is the hhea line gap less what the Windows box already exceeds the hhea one by, scaled
    /// and rounded. Reproduces GDI exactly for 20 faces at every ppem from 6 to 130 (2026-11-20). A
    /// font with no OS/2 table falls back to the hhea box.
    /// </summary>
    public (int Height, int ExternalLeading) GdiCell(int ppem)
    {
        var ascent = WinAscent > 0 ? WinAscent : Ascender;
        var descent = WinAscent > 0 ? WinDescent : -Descender;
        int above;
        int below;
        if (PixelExtents?.TryGetValue(ppem, out var hinted) == true)
        {
            (above, below) = hinted;
        }
        else
        {
            above = (int) Math.Round((double) ascent * ppem / UnitsPerEm, MidpointRounding.AwayFromZero);
            below = (int) Math.Round((double) descent * ppem / UnitsPerEm, MidpointRounding.AwayFromZero);
        }

        var gap = Math.Max(0, LineGap - (ascent + descent - (Ascender - Descender)));
        var leading = (int) Math.Round((double) gap * ppem / UnitsPerEm, MidpointRounding.AwayFromZero);
        return (above + below, leading);
    }

    /// <summary>
    /// <c>OS/2.usWinAscent</c> — the ascent Windows lays text out against for a font that does not opt into
    /// typographic metrics. Zero when the font declares no <c>OS/2</c> table.
    /// </summary>
    public int WinAscent { get; init; }

    /// <summary><c>OS/2.usWinDescent</c> — the descent below the baseline Windows reserves (positive). Zero when the font declares no <c>OS/2</c> table.</summary>
    public int WinDescent { get; init; }

    /// <summary><c>OS/2.sTypoAscender</c> — the typographic ascent. Zero when the font declares no <c>OS/2</c> table.</summary>
    public int TypoAscender { get; init; }

    /// <summary><c>OS/2.sTypoDescender</c> — the typographic descent (negative in the font). Zero when the font declares no <c>OS/2</c> table.</summary>
    public int TypoDescender { get; init; }

    /// <summary><c>OS/2.sTypoLineGap</c> — the typographic line gap. Zero when the font declares no <c>OS/2</c> table.</summary>
    public int TypoLineGap { get; init; }

    /// <summary><c>OS/2.fsSelection</c> bit 7 (USE_TYPO_METRICS) — the font opts into typographic metrics.</summary>
    public bool UseTypoMetrics { get; init; }

    /// <summary>
    /// <c>OS/2.usWeightClass</c> — 400 for a regular face, 700 for a bold one. Zero when the font declares
    /// no <c>OS/2</c> table. It decides whether a bold run is drawn in a bold face or has to be emboldened
    /// (<see cref="BoldSimulation"/>).
    /// </summary>
    public int Weight { get; init; }

    /// <summary>
    /// <c>OS/2.xAvgCharWidth</c>, in font units: the character Word measures a stretched font by (<c>w:w</c>).
    /// Zero when the font declares no <c>OS/2</c> table.
    /// </summary>
    public int AverageAdvance { get; init; }

    /// <summary>
    /// What sort of face it is, from <c>OS/2.panose</c>: which fonts a character it lacks is borrowed from
    /// (<see cref="GlyphLenders"/>).
    /// </summary>
    public FontKind Kind { get; init; }

    /// <summary>
    /// The font carries an <c>fvar</c> table: it is a variable font, and the metrics here are those of
    /// its default instance.
    /// </summary>
    public bool IsVariable { get; init; }

    /// <summary>
    /// The strikethrough stroke (<c>OS/2</c> <c>yStrikeoutPosition</c> / <c>yStrikeoutSize</c>), in
    /// font units: how far the stroke's top sits above the baseline, and its thickness. Zero when the
    /// font declares no <c>OS/2</c> table. Word draws a footnote separator as exactly this stroke of the
    /// separator paragraph's font (<c>_probe_fn_l/_m/_o</c>, 2026-09-05).
    /// </summary>
    public int StrikeoutPosition { get; init; }

    public int StrikeoutSize { get; init; }

    /// <summary>
    /// The descent below the baseline that Word reserves at the bottom of the line box — the same
    /// family <see cref="LineBoxUnits"/> is built from: <c>−sTypoDescender</c> for a font that sets
    /// USE_TYPO_METRICS, <c>usWinDescent</c> for any other OS/2-bearing font, the hhea descender
    /// for a font with no <c>OS/2</c> table. An <see cref="EastAsian"/> face has the lower half of its
    /// extra leading under that.
    /// </summary>
    public int DescentUnits => FaceDescentUnits + EastAsianLeadingUnits;

    int FaceDescentUnits
    {
        get
        {
            if (UseTypoMetrics)
            {
                return -TypoDescender;
            }

            if (WinAscent > 0)
            {
                return WinDescent;
            }

            return -Descender;
        }
    }

    /// <summary>
    /// The ascent and descent PowerPoint divides a slide's line by, no East Asian leading and, for a
    /// font that does not set USE_TYPO_METRICS, no line gap in either: <c>usWinAscent</c> and
    /// <c>usWinDescent</c>. A font that sets the flag has its typographic box, the gap counted as
    /// ascent. Probed in PowerPoint 16 (2026-12-24) on 38 faces, by the height it gives the last line of
    /// a text body (<c>CanonicalParagraphMeasurer.SlideAscent</c>): each is within 0.0002 em of this,
    /// Gabriola's 0.2233 em among them, where the box without the gap would give 0.3797.
    /// </summary>
    public (int Ascent, int Descent) SlideExtentUnits
    {
        get
        {
            var descent = FaceDescentUnits;
            if (UseTypoMetrics)
            {
                return (FaceBoxUnits - descent, descent);
            }

            if (WinAscent > 0)
            {
                return (WinAscent, descent);
            }

            return (Ascender, descent);
        }
    }

    /// <summary>
    /// Where the baseline sits below the top of the line box: the box minus <see cref="DescentUnits"/>,
    /// so the line gap / external leading is stacked ABOVE the text and the descent is what remains
    /// below it. Word-measured 2026-09-04 (<c>_probe_baseline</c> / <c>_probe_baseline2</c>: 23 faces at
    /// 24/48/96pt, first baseline read from the XPS <c>Glyphs</c> origin against the page's top margin,
    /// both flagged and unflagged faces, static and variable). Every face lands here; <c>usWinAscent</c>
    /// agrees only on faces with no leading (Calibri, Segoe UI, Baskerville Old Face) and is 0.071 em
    /// low on Aptos, 0.033 em on Arial, 0.19 em on Gabriola. The two halves of the rule:
    /// <list type="bullet">
    /// <item>A flagged font takes the TYPO box and descent — Aptos 48pt sits 75px down a 98px box
    /// (typo 0.939 em; usWinAscent would be 81px), Gabriola 1.384 em (typo ascender 0.684 plus its
    /// 0.7 em typo line gap on top; usWinAscent 1.191). Bahnschrift's 0.994 em is typo ascender + typo
    /// gap, which merely equals its usWinAscent.</item>
    /// <item>An unflagged font takes the GDI cell plus external leading, leading on top — Arial's 67-unit
    /// hhea gap raises its baseline from 0.905 em to 0.938 em; Times New Roman's 87 from 0.891 to 0.934.</item>
    /// </list>
    /// </summary>
    public int BaselineAscentUnits => LineBoxUnits - DescentUnits;

    /// <summary>
    /// The baseline's distance below the line-box top, in points at <paramref name="sizePoints"/>. The
    /// descent is a whole number of pixels on Word's 120-dpi layout grid: the probe's baselines are
    /// <c>round(box px) − round(descent px)</c> on 65 of 68 face/size rows, the other three one pixel
    /// off (Word rounds Verdana 96pt's 33.59px descent down); <c>round(ascent + gap)</c> is worse
    /// (10 misses, Calibri 48pt alone lands 77px against its 76.17). The box itself stays fractional
    /// here — its snap is the per-line accumulation the fragmenter deliberately does not reproduce
    /// (<c>docs/word-features.md</c>, Line Spacing) — so only the descent term is quantised.
    /// </summary>
    public double BaselineAscentPoints(double sizePoints)
    {
        var descentPixels = Math.Round((double) DescentUnits / UnitsPerEm * sizePoints * CanonicalTextMeasurer.ReferenceDpi / 72.0, MidpointRounding.AwayFromZero);
        return LinePitchPoints(sizePoints) - descentPixels * 72.0 / CanonicalTextMeasurer.ReferenceDpi;
    }

    /// <summary>
    /// Horizontal advance widths from <c>hmtx</c>, one per glyph up to <c>hhea.numberOfHMetrics</c>.
    /// Monospaced-tail glyphs past that index reuse the last entry (the OpenType convention for CJK
    /// fonts whose trailing glyphs share one advance). Empty when the font declares no <c>hmtx</c>.
    /// </summary>
    public IReadOnlyList<ushort> AdvanceWidths { get; init; } = [];

    /// <summary>
    /// Codepoint → glyph id, parsed from a Unicode <c>cmap</c> subtable (format 4 or 12), or from a
    /// symbol font's Windows Symbol subtable, whose codes sit in the F000–F0FF block. Unmapped
    /// codepoints resolve to glyph 0 (<c>.notdef</c>) via <see cref="AdvanceUnits"/>. Empty when the
    /// font declares no supported <c>cmap</c>.
    /// </summary>
    public IReadOnlyDictionary<int, ushort> GlyphForCodepoint { get; init; } = new Dictionary<int, ushort>();

    /// <summary>Whether the font has every printable ASCII character, so that text of nothing else needs no looking through.</summary>
    public bool HasAscii { get; init; }

    /// <summary>
    /// Whether the font has a glyph for <paramref name="codepoint"/>. A symbol font has one for a byte it
    /// keys in the F000 block (<see cref="SymbolFonts"/>).
    /// </summary>
    public bool Has(int codepoint) =>
        GlyphForCodepoint.ContainsKey(codepoint) ||
        (codepoint <= 0xFF && GlyphForCodepoint.ContainsKey(0xF000 + codepoint));

    /// <summary>
    /// Pair kerning (<see cref="PairKerning"/>), or null for a font without usable pair data. Word
    /// applies these adjustments when kerning is enabled for a run (<c>w:kern</c>; the built-in
    /// Normal of a document with no docDefaults kerns by default — <c>_probe_kern_*</c>), and its
    /// layout takes them linearly, as <see cref="CanonicalTextMeasurer.LinearPixels"/> does.
    /// </summary>
    public PairKerning? KernPairs { get; init; }

    /// <summary>
    /// The font's glyph substitutions, which a run's ligatures, figures, stylistic sets and contextual
    /// alternates are (<see cref="Substitute"/>). Null for a font without any.
    /// </summary>
    public GsubTable? Substitutions { get; init; }

    /// <summary>
    /// The glyphs an emoji font puts several characters together in: a digit in its keycap, a hand in a
    /// skin tone, a person joined to what they do. Null for any other font.
    /// </summary>
    public GsubLigatureTable? Compositions { get; init; }

    /// <summary>
    /// The glyphs of a text in an emoji font, those it puts together as one
    /// (<see cref="Compositions"/>). Null for any other font, whose characters are a glyph each.
    /// </summary>
    public IReadOnlyList<ushort>? Compose(string text)
    {
        if (Compositions is not { } compositions)
        {
            return null;
        }

        return compositions.Substitute([.. text.EnumerateRunes().Select(_ => GlyphId(_.Value))]);
    }

    /// <summary>
    /// The glyphs of <paramref name="text"/> where <paramref name="features"/> make any of them another than
    /// its character's own, and null where they do not. An emoji font has the glyphs it puts together itself
    /// (<see cref="Compositions"/>) and no other.
    /// </summary>
    public IReadOnlyList<GlyphCluster>? Substitute(string text, GlyphFeatures features)
    {
        if (features.IsNone ||
            Substitutions == null ||
            Compositions != null)
        {
            return null;
        }

        return Substitutions.Substitute(Glyphs(text), features);
    }

    /// <summary>The glyph of each character of <paramref name="text"/>, nothing put together.</summary>
    public IReadOnlyList<GlyphCluster> Glyphs(string text)
    {
        var glyphs = new List<GlyphCluster>(text.Length);
        var index = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            glyphs.Add(new(GlyphId(rune.Value), index, rune.Utf16SequenceLength));
            index += rune.Utf16SequenceLength;
        }

        return glyphs;
    }

    /// <summary>
    /// The glyph <paramref name="text"/> has at <paramref name="index"/>, its advance in design units, and
    /// how many characters it is for: one (a surrogate pair whole), or in an emoji font the several it puts
    /// together (<see cref="Compositions"/>).
    /// </summary>
    public (ushort Glyph, int Units, int Length) GlyphAt(string text, int index)
    {
        if (Compositions != null)
        {
            var element = text.Substring(index, StringInfo.GetNextTextElementLength(text.AsSpan(index)));
            if (Compose(element) is [var composed])
            {
                return (composed, GlyphAdvanceUnits(composed), element.Length);
            }
        }

        var glyph = GlyphId(char.ConvertToUtf32(text, index));
        return (
            glyph,
            GlyphAdvanceUnits(glyph),
            char.IsHighSurrogate(text[index]) && index + 1 < text.Length ? 2 : 1);
    }

    /// <summary>The glyph id <paramref name="codepoint"/> maps to — glyph 0 (<c>.notdef</c>) when unmapped.</summary>
    public ushort GlyphId(int codepoint) => GlyphForCodepoint.GetValueOrDefault(codepoint, (ushort) 0);

    /// <summary>
    /// The horizontal advance of <paramref name="codepoint"/> in design units. Falls back to the last
    /// <c>hmtx</c> entry for glyphs past the metric count, and to glyph 0 for unmapped codepoints.
    /// Returns 0 when the font carries no advance data.
    /// </summary>
    public int AdvanceUnits(int codepoint) =>
        GlyphAdvanceUnits(GlyphForCodepoint.GetValueOrDefault(codepoint, (ushort) 0));

    /// <summary>
    /// The horizontal advance of glyph <paramref name="glyph"/> in design units, falling back to the
    /// last <c>hmtx</c> entry past the metric count; 0 when the font carries no advance data.
    /// </summary>
    public int GlyphAdvanceUnits(ushort glyph)
    {
        if (AdvanceWidths.Count == 0)
        {
            return 0;
        }

        if (glyph < AdvanceWidths.Count)
        {
            return AdvanceWidths[glyph];
        }

        return AdvanceWidths[^1];
    }
}
