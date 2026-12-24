namespace Morph;

/// <summary>
/// What a table's row says of one of its cells. Lengths are in twips; a margin is null where the row's own holds.
/// </summary>
sealed record RtfCell
{
    /// <summary>Where the cell ends, from the same place the row's start is measured from.</summary>
    public int End { get; init; }

    public RtfBorder? Top { get; init; }
    public RtfBorder? Left { get; init; }
    public RtfBorder? Bottom { get; init; }
    public RtfBorder? Right { get; init; }

    /// <summary>The line from the top left corner to the bottom right one.</summary>
    public RtfBorder? Falling { get; init; }

    /// <summary>The line from the bottom left corner to the top right one.</summary>
    public RtfBorder? Rising { get; init; }

    public RtfShading Shading { get; init; }

    /// <summary>The value of <c>w:vAlign</c>, null for the top.</summary>
    public string? Alignment { get; init; }

    /// <summary>The value of <c>w:textDirection</c>, null for text that runs across.</summary>
    public string? Direction { get; init; }

    public int? TopMargin { get; init; }
    public int? LeftMargin { get; init; }
    public int? BottomMargin { get; init; }
    public int? RightMargin { get; init; }

    /// <summary>The first of cells merged across, or one merged into it.</summary>
    public bool MergesAcross { get; init; }

    public bool MergedAcross { get; init; }

    /// <summary>The first of cells merged down, or one merged into it.</summary>
    public bool MergesDown { get; init; }

    public bool MergedDown { get; init; }

    public bool NoWrap { get; init; }

    /// <summary>
    /// What <see cref="Width"/> is: 1 for a cell as wide as what is in it, where <see cref="End"/> is only where it
    /// last ended, 2 for fiftieths of a percent of the table's width and 3 for twips.
    /// </summary>
    public int WidthKind { get; init; }

    public int Width { get; init; }
}
