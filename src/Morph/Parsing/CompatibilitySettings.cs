/// <summary>
/// Word compatibility settings that affect layout behavior.
/// Based on settings from settings.xml w:compat section.
/// </summary>
sealed class CompatibilitySettings
{
    /// <summary>
    /// Word compatibility mode version.
    /// 11 = Word 2003, 12 = Word 2007 (ECMA-376), 14 = Word 2010, 15 = Word 2013+
    /// The record default of 15 (modern behavior) applies to HTML-sourced documents; the DOCX
    /// parser supplies 12 when the document declares no compatibilityMode, matching Word.
    /// </summary>
    public int CompatibilityMode { get; init; } = 15;

    /// <summary>
    /// Whether to use legacy line spacing in table cells.
    /// For compatibility mode 14 or lower, table cells may use different line spacing rules.
    /// </summary>
    public bool UseLegacyTableLineSpacing => CompatibilityMode <= 14;

    /// <summary>
    /// Whether to add extra line spacing to table cells (Word 2013+ behavior).
    /// In mode 15+, table cells may get additional line spacing for single-spaced text.
    /// </summary>
    public bool AddLineSpacingToTableCells => CompatibilityMode >= 15;

    /// <summary>
    /// Whether a justified line may take one more word than fits by narrowing its spaces (Word 2013+
    /// behavior). In mode 14 and older a justified line breaks exactly where a left-aligned one does.
    /// The rule and its Word probe are on <c>CanonicalParagraphMeasurer.BuildWrap</c>.
    /// </summary>
    public bool SqueezesJustifiedLines => CompatibilityMode >= 15;

    /// <summary>
    /// Whether a right, centre or decimal stop past the measure a paragraph is set in stands at the
    /// measure's edge (Word 2013+ behavior). In mode 14 and older Word sets the text at the stop
    /// itself, out past a cell's edge or the right margin. Probed 2026-11-01 (<c>_probe_tabspill</c>,
    /// a right stop with 16pt text after it): in a 250pt cell with 36pt of right padding, stops at
    /// 241, 450 and 550pt all end at the content edge, 214pt, in mode 15, and end on the stop in a
    /// document declaring no mode; body paragraphs past the 468pt measure the same. The clamp is
    /// <c>TabStopResolver.Resolve</c>'s.
    /// </summary>
    public bool ClampsTabStops => CompatibilityMode >= 15;

    /// <summary>
    /// Whether a paragraph that opens its page with <c>w:pageBreakBefore</c> keeps the part of its
    /// spacing-before that exceeds the previous paragraph's spacing-after (Word 2010 and older
    /// behavior). In mode 15 it keeps none. The Word probe is on <c>Fragmenter.PlaceParagraph</c>.
    /// </summary>
    public bool KeepsSpacingBeforeAfterPageBreakBefore => CompatibilityMode <= 14;

    /// <summary>
    /// The room beside a text frame (<c>w:framePr</c>) that text is set in, in points: past 18pt from
    /// Word 2013 on, and past an inch in mode 14 and older, where a picture's text takes 18pt in every
    /// mode. The Word probe is on <c>Fragmenter.AddFrame</c>.
    /// </summary>
    public float LeastBesideFrame => CompatibilityMode >= 15 ? 18.01f : 72.01f;

    /// <summary>
    /// Whether the rows a repeated header row's vertical merge runs down into are repeated with it
    /// (Word 2013+ behavior). In mode 14 and older Word repeats the flagged rows alone. The Word probe
    /// is on <c>Fragmenter.PlaceTableRowByRowSteps</c>.
    /// </summary>
    public bool RepeatsRowsMergedWithHeader => CompatibilityMode >= 15;

    /// <summary>
    /// <c>w:doNotUseHTMLParagraphAutoSpacing</c>: a paragraph whose spacing is "Auto"
    /// (<c>w:beforeAutospacing</c> / <c>w:afterAutospacing</c>) takes the amount declared beside the
    /// flag, everywhere, where a document without the setting gives it 14pt and nothing at a cell's
    /// edge or inside a list. The probe is on <c>DocumentParser.ResolveAutoSpacing</c>.
    /// </summary>
    public bool UsesFixedAutoSpacing { get; init; }

    /// <summary>
    /// <c>w:noTabHangInd</c>, Word's "Don't add automatic tab stop for hanging indent": a tab on a
    /// hanging first line does not stop at the LeftIndent, and goes on to the paragraph's own stops or
    /// the default ones. Without it the hanging indent is a Left stop
    /// (<c>CanonicalParagraphMeasurer.WithHangingStop</c>).
    /// </summary>
    public bool NoHangingIndentTabStop { get; init; }

    /// <summary>
    /// PowerPoint's single line: a slide's text sets its single-spaced line at 1.2 times its size,
    /// whatever the face, where Word's is the face's own line box (ascent, descent and gap). Measured
    /// off PowerPoint's own export of Basic.pptx (2026-11-03): 36pt Arial Black — whose box is 1.41
    /// em — on a 1.208 em pitch, 18pt and 24pt (at 150%) Sabon Next LT on 1.208 and 1.203, and over
    /// COM (2026-12-24) in 38 faces, the East Asian ones as any other: 1.2 to four figures in each.
    /// Where the baseline stands in that line does depend on the face
    /// (<c>CanonicalParagraphMeasurer.SlideAscent</c>). Set by the presentation parser; the measurer
    /// reads it.
    /// </summary>
    public bool UsesSlideLinePitch { get; init; }

    /// <summary>
    /// Text drawn at its linear advances rather than at Word's whole pixels: Excel prints at the
    /// printer's resolution. Under Word's 120-dpi pen social-media-editorial-theme-calendar's
    /// "Grand opening announcement", Arial at 7.08pt, drew 134px wide at 96 dpi against Excel's 125
    /// and its own linear 127.5. A slide draws linearly too (<see cref="UsesSlideLinePitch"/>). Set by
    /// the spreadsheet parser; the measurer reads it (<c>CanonicalParagraphMeasurer</c>).
    /// </summary>
    public bool DrawsAtLinearAdvances { get; init; }

    /// <summary>
    /// Whether the pages are drawn as Word draws them, on the pixels of its 120-dpi grid
    /// (<c>WordPixel</c>, <c>PageStretch</c>): not a workbook's or a slide's.
    /// </summary>
    public bool DrawsOnWordPixels => !DrawsAtLinearAdvances && !UsesSlideLinePitch;

    /// <summary>
    /// Whether these are the settings <paramref name="other"/> has, every one: what is measured under the
    /// one is then what is measured under the other (<c>MeasureMemory</c>). A setting added above has to
    /// be compared here.
    /// </summary>
    public bool Same(CompatibilitySettings other) =>
        CompatibilityMode == other.CompatibilityMode &&
        UsesFixedAutoSpacing == other.UsesFixedAutoSpacing &&
        NoHangingIndentTabStop == other.NoHangingIndentTabStop &&
        UsesSlideLinePitch == other.UsesSlideLinePitch &&
        DrawsAtLinearAdvances == other.DrawsAtLinearAdvances;
}
