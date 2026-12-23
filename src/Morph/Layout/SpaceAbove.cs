/// <summary>
/// What the element placed last leaves for the one after it, in a container whose paragraphs and tables
/// stack without breaking: a header, a footer, a note. The default is the container's start, where
/// nothing stands above. The gap itself is <see cref="ParagraphGap"/>'s, as in the body.
/// </summary>
readonly record struct SpaceAbove(float After, bool Contextual, string? StyleKey, bool IsParagraph)
{
    public static SpaceAbove Paragraph(ParagraphProperties properties) =>
        new((float) properties.SpacingAfterPoints, properties.ContextualSpacing, ParagraphGap.StyleKey(properties), true);

    /// <summary>What is kept of the space after the element above, and of the paragraph's space before.</summary>
    public (float After, float Before) Between(ParagraphProperties current) =>
        ParagraphGap.Between(After, Contextual, StyleKey, IsParagraph, current);

    /// <summary>What is kept of the space after the element above, ahead of a table.</summary>
    public float BeforeTable(TableElement table) =>
        ParagraphGap.BeforeTable(After, Contextual, StyleKey, IsParagraph, table);
}
