/// <summary>
/// A paragraph <see cref="HtmlParser"/> has read, or a table or a rule. How a paragraph is spaced depends on what
/// comes after it and on the elements around it, so it is made once all of them are known.
/// </summary>
sealed class HtmlBlock
{
    /// <summary>The table or the rule this is, null for a paragraph.</summary>
    public DocumentElement? Element { get; init; }

    public IReadOnlyList<Run> Runs { get; init; } = [];

    public ParagraphProperties? Properties { get; init; }

    /// <summary>
    /// The space over this in points, null where Word spaces it automatically: 14pt, which collapses with the
    /// space under what is above, and stands under a table but not at the top of a cell or a page.
    /// </summary>
    public double? Top { get; set; }

    /// <summary>The space under this in points, null where Word spaces it automatically.</summary>
    public double? Bottom { get; set; }

    /// <summary>
    /// The outermost list this is an item of, null for what carries no marker. Word leaves no space between two
    /// items of one list.
    /// </summary>
    public IElement? List { get; init; }
}
