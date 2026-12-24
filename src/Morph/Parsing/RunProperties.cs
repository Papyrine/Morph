/// <summary>
/// Run-level text properties.
/// </summary>
sealed record RunProperties
{
    public string FontFamily { get; init; } = DefaultFontSettings.DefaultFont;

    /// <summary>
    /// The font the run's Chinese, Japanese and Korean characters are set in
    /// (<c>w:rFonts/@w:eastAsia</c>), whatever <see cref="FontFamily"/> has
    /// (<see cref="GlyphBorrower"/>). Only a run holding any has it: empty in a Word document that names no
    /// font for them, null in a format that has no such setting.
    /// </summary>
    public string? EastAsiaFontFamily { get; init; }

    /// <summary>
    /// Set by the layout engine, never by a parser: this is a piece of a run whose own font lacks its
    /// characters, and <see cref="FontFamily"/> the font it borrows them from (<see cref="GlyphBorrower"/>).
    /// What is held here is the run's properties as they were. Null for everything in its own font.
    /// </summary>
    public RunProperties? Borrower { get; init; }

    public double FontSizePoints { get; init; } = 11;

    /// <summary>
    /// Set by the layout engine, never by a parser: this is some small capitals of a run
    /// (<see cref="SmallCapsExpander"/>), and this the size of the run, which the rules under and through them
    /// go by. Word draws one rule the length of the run (XPS-read 2026-12-24). Null for everything else.
    /// </summary>
    public double? RuledSizePoints { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }

    /// <summary>
    /// Underline colour from <c>w:u/@w:color</c> (hex, no #). Null (or "auto" in the source)
    /// means the run's own text colour, which is Word's default.
    /// </summary>
    public string? UnderlineColorHex { get; init; }

    /// <summary>The underline's style (<c>w:u/@w:val</c>); meaningful only when <see cref="Underline"/> is set.</summary>
    public UnderlineStyle UnderlineStyle { get; init; }

    /// <summary>Whether <c>w:u/@w:val</c> is <c>double</c> — two thin rules instead of one.</summary>
    public bool DoubleUnderline => UnderlineStyle == UnderlineStyle.Double;

    /// <summary>
    /// The underline's kind as w:u writes it (<c>single</c>, <c>dotted</c>, <c>wave</c> …), when the
    /// run's own properties name one; null when they do not. Read by the editor's Font dialog, which
    /// shows what is set rather than what is inherited; rendering draws the resolved
    /// <see cref="UnderlineStyle"/>.
    /// </summary>
    public string? DirectUnderline { get; init; }

    /// <summary>
    /// Double strikethrough (w:dstrike), when the run's own properties turn it on; null otherwise. Read by
    /// the editor's Font dialog; rendering draws the resolved <see cref="DoubleStrikethrough"/>.
    /// </summary>
    public bool? DirectDoubleStrikethrough { get; init; }

    /// <summary>
    /// Whether the run carries a tracked change: an insertion or a deletion, which also recolour it,
    /// or a change of its formatting, which does not. Word's markup view draws a vertical change bar
    /// in the left margin beside any line containing one (<see cref="PlacedLine.ChangeBar"/>).
    /// </summary>
    public bool IsRevisionMark { get; init; }

    /// <summary>
    /// Whether the run is text a tracked change inserted or deleted. Its look is then Word's markup
    /// (recoloured, underlined or struck through), and <see cref="Unmarked"/> is its own.
    /// </summary>
    public TrackedRevision Revision { get; init; }

    /// <summary>
    /// For an inserted or deleted run, its properties before Word's markup was laid over them. The
    /// markup sets only the colour, the underline and the strike, so those of these are how the run
    /// reads once the change is accepted or rejected (<see cref="WithoutRevisionMarkup"/>); its other
    /// properties may have been worked on since. Null otherwise.
    /// </summary>
    public RunProperties? Unmarked { get; init; }

    /// <summary>These properties without Word's markup of a tracked insertion or deletion.</summary>
    public RunProperties WithoutRevisionMarkup()
    {
        if (Unmarked == null)
        {
            return this;
        }

        return this with
        {
            ColorHex = Unmarked.ColorHex,
            Underline = Unmarked.Underline,
            Strikethrough = Unmarked.Strikethrough,
            Unmarked = null
        };
    }

    /// <summary>
    /// The id (<c>w:id</c>) of the comment whose range holds the run, the innermost where ranges nest;
    /// null outside every comment. Read only when the comment markup is drawn
    /// (<see cref="ExportOptions.ShowComments"/>), which highlights the range and ties its balloon
    /// to it.
    /// </summary>
    public string? CommentId { get; init; }

    public bool Strikethrough { get; init; }

    /// <summary>
    /// <c>w:dstrike</c> — two strike rules instead of one (<see cref="TextDecorations"/>). Word draws the
    /// double alone when both are on.
    /// </summary>
    public bool DoubleStrikethrough { get; init; }

    /// <summary>
    /// <c>w:em</c>: the mark over or under each character (<see cref="EmphasisMarks"/>).
    /// </summary>
    public EmphasisMark EmphasisMark { get; init; }

    public bool AllCaps { get; init; }

    public bool SmallCaps { get; init; }

    // null = black. AARRGGBB where the text is translucent, and wholly clear for w14:noFill.
    public string? ColorHex { get; init; }

    /// <summary>
    /// The gradient the glyphs and the run's own rules are drawn in (<c>w14:textFill</c>), over the box the
    /// layout gives it (<see cref="PlacedRun.FillBox"/>). Null for text of one colour;
    /// <see cref="ColorHex"/> is then the gradient's average, for what can only be drawn in one.
    /// </summary>
    public GradientFill? Gradient { get; init; }

    /// <summary>
    /// Background/shading color for text (from w:shd element).
    /// </summary>
    public string? BackgroundColorHex { get; init; }

    /// <summary>
    /// Extra spacing between characters in points (from w:spacing in rPr).
    /// Positive values expand, negative values condense.
    /// </summary>
    public double CharacterSpacingPoints { get; init; }

    /// <summary>
    /// <c>w:w</c>: the run's glyphs stretched or condensed horizontally, as a percent of their width —
    /// advances and outlines alike, heights untouched. Word-probed (<c>character_scale</c>, 2026-10-21):
    /// the XPS draws a scaled run under a pure x-scale matrix (<c>0.5,0,0,1</c> at 50%), and the line
    /// breaks where the scaled widths say.
    /// </summary>
    public double CharacterScalePercent { get; init; } = 100;

    /// <summary>
    /// Set by the layout engine, never by a parser: this bold run resolved a face that is not bold, so a
    /// painter emboldens the glyphs as Word does (<see cref="BoldSimulation"/>).
    /// </summary>
    public SyntheticBold SyntheticBold { get; init; }

    /// <summary>
    /// Vertical alignment for subscript/superscript text.
    /// </summary>
    public VerticalRunAlignment VerticalAlignment { get; init; } = VerticalRunAlignment.Baseline;

    /// <summary>
    /// How far a superscript (positive) or subscript (negative) stands off the baseline as a share of its
    /// size, where the file says (DrawingML's <c>a:rPr/@baseline</c>). Null for one set by Word's own
    /// measures (<see cref="VerticalRunPosition"/>).
    /// </summary>
    public double? BaselineOffset { get; init; }

    /// <summary>
    /// Minimum font size in points at which Word applies pair kerning (w:kern).
    /// Zero means "no explicit threshold". The renderer relies on the platform shaper for
    /// the actual kerning values; this field is captured for downstream inspection.
    /// </summary>
    public double KerningMinFontSizePoints { get; init; }

    /// <summary>
    /// OpenType ligature mode (w14:ligatures), as Word applies it: the DOCX parser takes it down the style
    /// ladder from the document defaults to the run, and it is <see cref="LigatureMode.None"/> where none of
    /// them names it, and always below compatibility mode 15. The layout sets each kind as the font does
    /// (<see cref="GlyphFeatures"/>). None for every other input.
    /// </summary>
    public LigatureMode Ligatures { get; init; } = LigatureMode.None;

    /// <summary>
    /// Whether the run asks for one of Word 2010's typographic features in compatibility mode 15: ligatures
    /// of any kind, a form or a spacing for its figures, a stylistic set or contextual alternates, declared
    /// on it or on its styles. Word then shapes it with the font's OpenType tables and gives it no pair of
    /// an old <c>kern</c> table, where the same run without one has them: eight <c>AV</c> in 24pt Garamond
    /// are 259.8pt wide with any of these and 221.4pt with none or in mode 14, while Calibri, whose
    /// <c>GPOS</c> kerns, stays at 204.0pt (Word 16, 2026-12-24). <c>w14:ligatures</c> of <c>none</c> asks
    /// for nothing. Tracked text has no ligatures, and asking for them alone there asks for nothing either:
    /// the eight <c>AV</c> tracked by a point are 237.6pt wide with <c>standard</c> or <c>all</c> as with
    /// nothing, and 276.0pt with old-style figures.
    /// </summary>
    public bool HasTypographicFeatures =>
        (CharacterSpacingPoints == 0 ? Typography : Typography & ~TypographicFeatures.Ligatures) != TypographicFeatures.None;

    /// <summary>
    /// The typographic features the run asks for, each taken down the style ladder by itself; none below
    /// compatibility mode 15, where Word draws the font's plain figures and letters, and for every other
    /// input. Which glyphs they make of the text is <see cref="GlyphFeatures"/>'s to say.
    /// </summary>
    public TypographicFeatures Typography { get; init; }

    /// <summary>
    /// Whether this run reads right-to-left (w:rtl). Renderer does not yet reverse text order.
    /// </summary>
    public bool IsRightToLeft { get; init; }

    /// <summary>The languages the run's text is in (<c>w:lang</c>), as the style chain and the run declare them.</summary>
    public LanguageTags? Languages { get; init; }

    /// <summary>Stroke around glyph outlines (w14:textOutline). Null = no outline.</summary>
    public TextOutline? Outline { get; init; }

    /// <summary>Drop-shadow behind text (w14:shadow). Null = no shadow.</summary>
    public TextShadow? Shadow { get; init; }

    /// <summary>
    /// The single-spaced line this run sets its line on, in points, in place of its face's own line
    /// box. Null for the face's own. A sheet's wrapped cell sets it: Excel stacks wrapped lines at the
    /// standard row height of each line's font (<c>ExcelRowHeights.LinePitch</c>).
    /// </summary>
    public double? LinePitchPoints { get; init; }

    /// <summary>
    /// How much of what <see cref="LinePitchPoints"/> adds over the face's own line box stands above
    /// the text rather than under it, from 0 to 1. Excel stacks a wrapped cell's lines a standard
    /// height apart and aligns the block as it aligns one line, so a cell of one line prints where
    /// the same text unwrapped does: all of it above in a bottom-aligned cell, none in a top-aligned
    /// one, half in a centred one.
    /// </summary>
    public double LinePitchShareAbove { get; init; } = 1;

    /// <summary>Soft halo around text (w14:glow). Null = no glow.</summary>
    public TextGlow? Glow { get; init; }

    /// <summary>Mirrored reflection below text (w14:reflection). Presence-only — full
    /// parameter set (alpha gradient, distance, blur, skew) is not modelled.</summary>
    public bool HasReflection { get; init; }

    /// <summary>
    /// <c>w:vanish</c> — when true, the run is hidden text and is
    /// skipped during layout and rendering. Word's <c>w:showHiddenText</c> setting could
    /// override this; Morph always honours hidden as the user-visible default.
    /// </summary>
    public bool Hidden { get; init; }

    /// <summary>
    /// Baseline shift in points (<c>w:position</c>; positive moves text up, negative down).
    /// Distinct from <see cref="VerticalAlignment"/>'s super/sub which also resizes.
    /// </summary>
    public double BaselineShiftPoints { get; init; }

    /// <summary>
    /// Per-run border (<c>w:bdr</c>). Drawn as a rectangle around the run's measured box.
    /// Null = no run border.
    /// </summary>
    public BorderEdge? Border { get; init; }

    /// <summary>
    /// <c>w:emboss</c> — 3D emboss effect (lighter glyph offset down-right of the main
    /// glyph). Approximated as a tonal effect; the renderer still uses the run's colour.
    /// </summary>
    public bool Emboss { get; init; }

    /// <summary>
    /// <c>w:imprint</c> — engrave (inverse emboss; darker glyph offset up-left).
    /// </summary>
    public bool Imprint { get; init; }

    /// <summary>
    /// <c>w:outline</c> — stroke-only text (no fill). When true, the renderer draws each
    /// glyph's outline using the run's colour rather than a filled fill.
    /// </summary>
    public bool OutlineOnly { get; init; }

    /// <summary>
    /// Bitmask view of which Word 2010+ text effects are present on the run, derived from
    /// <see cref="Outline"/>, <see cref="Shadow"/>, <see cref="Glow"/> and <see cref="HasReflection"/>.
    /// </summary>
    public TextEffects Effects =>
        (Shadow != null ? TextEffects.Shadow : TextEffects.None) |
        (Outline != null ? TextEffects.Outline : TextEffects.None) |
        (Glow != null ? TextEffects.Glow : TextEffects.None) |
        (HasReflection ? TextEffects.Reflection : TextEffects.None);
}
