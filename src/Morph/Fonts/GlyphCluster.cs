/// <summary>
/// One glyph of a text and the characters it draws, as UTF-16 indices into that text: one character, the
/// several of a ligature, or none for a glyph after the first of the several a font draws a character with.
/// </summary>
readonly record struct GlyphCluster(ushort Glyph, int Start, int Length)
{
    public int End => Start + Length;
}
