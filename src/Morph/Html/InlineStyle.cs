class InlineStyle
{
    /// <summary>What the element's text is aligned to, null when it does not say.</summary>
    public TextAlignment? Alignment { get; set; }

    public string? BackgroundColor { get; set; }

    /// <summary>The <c>text-indent</c> as it is written: an <c>em</c> of it is of the element's own text.</summary>
    public string? TextIndent { get; set; }

    /// <summary>The <c>line-height</c> as it is written, for <see cref="HtmlLineHeight.Read"/>.</summary>
    public string? LineHeight { get; set; }

    /// <summary>What Word's own <c>mso-line-height-rule</c> says a <c>line-height</c> is, exact or the least.</summary>
    public string? LineHeightRule { get; set; }

    public double? MarginLeftPoints { get; set; }
    public double? MarginRightPoints { get; set; }
    public double? MarginTopPoints { get; set; }
    public double? MarginBottomPoints { get; set; }

    /// <summary>The CSS border box, mapped onto the w:pBdr model Word's own HTML import
    /// produces; edges the style never declares are <see cref="BorderEdge.None"/>.</summary>
    public CellBorders? Borders { get; set; }

    // The CSS padding, as each bordered edge's w:space — whole points, like Word stores them.
    // Padding on a borderless edge is dropped, so these are only set where the edge exists.
    public double BorderTopSpacePoints { get; set; }
    public double BorderBottomSpacePoints { get; set; }
    public double BorderLeftSpacePoints { get; set; }
    public double BorderRightSpacePoints { get; set; }
}
