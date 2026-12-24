/// <summary>
/// What a paragraph's <c>w:framePr</c> says of the text frame it stands in, its style's attributes under
/// its own. A drop cap is a frame of another kind and stays on <see cref="ParagraphProperties.DropCap"/>.
///
/// A record so framed paragraphs are grouped by value: paragraphs one after another whose frames compare
/// equal stand in one frame, and any difference, even of a distance that moves nothing, makes another
/// (Word-probed 2026-12-25).
/// </summary>
sealed record ParagraphFrame
{
    /// <summary>
    /// The furthest a frame's offsets, sizes and distances reach, in points: 22 inches, the most Word lets
    /// a page be. What a file says past it is cut to it.
    /// </summary>
    public const double FurthestPoints = 1584;

    /// <summary>What the horizontal position is relative to (<c>w:hAnchor</c>).</summary>
    public HorizontalAnchor HorizontalAnchor { get; init; } = HorizontalAnchor.Column;

    /// <summary>What the vertical position is relative to (<c>w:vAnchor</c>).</summary>
    public VerticalAnchor VerticalAnchor { get; init; } = VerticalAnchor.Margin;

    /// <summary>Horizontal alignment within the anchor (<c>w:xAlign</c>). An offset of nothing is the left.</summary>
    public FrameHorizontalAlignment HorizontalAlignment { get; init; } = FrameHorizontalAlignment.Left;

    /// <summary>Vertical alignment within the anchor (<c>w:yAlign</c>). An offset of nothing is inline.</summary>
    public FrameVerticalAlignment VerticalAlignment { get; init; } = FrameVerticalAlignment.Inline;

    /// <summary>Explicit horizontal offset in points (<c>w:x</c>). Used when
    /// <see cref="HorizontalAlignment"/> is <see cref="FrameHorizontalAlignment.None"/>.</summary>
    public double XPoints { get; init; }

    /// <summary>Explicit vertical offset in points (<c>w:y</c>). Used when
    /// <see cref="VerticalAlignment"/> is <see cref="FrameVerticalAlignment.None"/>.</summary>
    public double YPoints { get; init; }

    /// <summary>Explicit frame width in points (<c>w:w</c>). Null = as wide as its one line, or as the
    /// column where it has more than one.</summary>
    public double? WidthPoints { get; init; }

    /// <summary>The height given in points (<c>w:h</c>), read as <see cref="HeightRule"/> says. Null = as
    /// tall as the content.</summary>
    public double? HeightPoints { get; init; }

    /// <summary>What <see cref="HeightPoints"/> is (<c>w:hRule</c>).</summary>
    public FrameHeightRule HeightRule { get; init; } = FrameHeightRule.AtLeast;

    /// <summary>How the text beside the frame is set (<c>w:wrap</c>).</summary>
    public FrameWrap Wrap { get; init; } = FrameWrap.Auto;

    /// <summary>The room kept clear at the frame's sides, in points (<c>w:hSpace</c>).</summary>
    public double HorizontalSpacePoints { get; init; }

    /// <summary>The room kept clear above and below the frame, in points (<c>w:vSpace</c>).</summary>
    public double VerticalSpacePoints { get; init; }

    /// <summary>
    /// Whether Word makes a frame of it. One that says only what a frame says by default is none, and
    /// Word's editor writes such a one on a paragraph it takes out of a frame its style puts it in:
    /// <c>w:wrap="auto" w:hAnchor="text" w:vAnchor="margin" w:xAlign="left" w:yAlign="inline"</c>. The
    /// vertical anchor of the page makes none either, nor do the distances, a height rule without a height,
    /// <c>w:lines</c> or <c>w:anchorLock</c> (each alone on a paragraph and read over COM, 2026-12-25).
    /// </summary>
    public bool IsFrame =>
        WidthPoints != null ||
        HeightPoints != null ||
        HorizontalAnchor != HorizontalAnchor.Column ||
        VerticalAnchor == VerticalAnchor.Paragraph ||
        Wrap != FrameWrap.Auto ||
        HorizontalAlignment != FrameHorizontalAlignment.Left ||
        VerticalAlignment != FrameVerticalAlignment.Inline;
}
