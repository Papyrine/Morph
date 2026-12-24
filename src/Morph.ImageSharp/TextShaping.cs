/// <summary>
/// Translation between Morph's run model and SixLabors.Fonts shaping options. Kerning is a setting of its
/// own (<see cref="KerningMode"/>); the standard ligatures are not, and are made of any text given whole, so
/// a run that has none is drawn by its glyphs instead (<see cref="ImageSharpPainter.DrawnGlyphs"/>).
/// </summary>
static class TextShaping
{
    // The same question the measurer asks: the run kerns when its size reaches the resolved w:kern
    // threshold, and a threshold of zero is kerning off (the parser resolves the cascade, a document
    // with no docDefaults included). The ink then matches the measure.
    public static KerningMode ResolveKerningMode(RunProperties props)
    {
        if (CanonicalParagraphMeasurer.KerningEnabled(props))
        {
            return KerningMode.Standard;
        }

        return KerningMode.None;
    }

    // What SixLabors.Fonts substitutes unasked
    static readonly GlyphFeatures unasked = new(LigatureMode.Standard | LigatureMode.Contextual, TypographicFeatures.ContextualAlternates);

    /// <summary>
    /// Whether SixLabors.Fonts draws <paramref name="text"/> with other glyphs than its characters' own.
    /// </summary>
    public static bool MakesLigatures(FontMetrics metrics, string text) => metrics.Substitute(text, unasked) != null;
}
