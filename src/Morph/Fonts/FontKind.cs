/// <summary>
/// What sort of face a font is, as far as it decides which fonts Word borrows a missing character from
/// (<see cref="GlyphLenders"/>). Read from the font's PANOSE classification by
/// <see cref="FontMetricsReader"/>.
/// </summary>
enum FontKind
{
    /// <summary>A serif face, and any that is neither of the others: a script, a decorative face.</summary>
    Serif,

    /// <summary>A Latin text face without serifs.</summary>
    Sans,

    /// <summary>A Latin text face whose glyphs are all one width.</summary>
    Fixed
}
