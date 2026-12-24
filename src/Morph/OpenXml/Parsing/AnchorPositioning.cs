/// <summary>
/// Positioning information extracted from an anchor element.
/// </summary>
internal readonly struct AnchorPositioning
{
    public double HorizontalPositionPoints { get; init; }
    public double VerticalPositionPoints { get; init; }
    public HorizontalAnchor HorizontalAnchor { get; init; }
    public VerticalAnchor VerticalAnchor { get; init; }
    public bool BehindText { get; init; }

    /// <summary>
    /// <c>wp:anchor@relativeHeight</c> — the drawing's position in Word's single z-space. Every
    /// floating drawing draws in ascending order of this value (a shape can sit entirely beneath
    /// a sibling anchored later in the document); behind-text vs in-front is a separate flag.
    /// </summary>
    public uint RelativeHeight { get; init; }

    /// <summary>
    /// <c>wp:anchor@layoutInCell</c> (default true): when the anchor sits inside a table cell,
    /// the drawing positions relative to that CELL — page/margin-relative anchors resolve
    /// against the cell's frame, not the real page. False escapes the cell.
    /// </summary>
    public bool LayoutInCell { get; init; }

    public double? WidthPercent { get; init; }
    public SizeRelativeFrom WidthRelativeFrom { get; init; }
    public double? HeightPercent { get; init; }
    public SizeRelativeFrom HeightRelativeFrom { get; init; }

    /// <summary>
    /// Horizontal position as a fraction (0..1) of the anchor's reference frame, parsed from
    /// <c>wp14:pctPosHOffset</c>. Null when no percentage positioning is present.
    /// When set, the renderer overrides <see cref="HorizontalPositionPoints"/>.
    /// </summary>
    public double? HorizontalPositionPercent { get; init; }

    /// <summary>
    /// Vertical position as a fraction (0..1) of the anchor's reference frame, parsed from
    /// <c>wp14:pctPosVOffset</c>. Null when no percentage positioning is present.
    /// </summary>
    public double? VerticalPositionPercent { get; init; }

    /// <summary>
    /// The margin strip the anchor positions against (<c>topMargin</c> / <c>bottomMargin</c>), whose extent
    /// waits for the page's bands; null for every other reference.
    /// </summary>
    public MarginStrip? VerticalStrip { get; init; }

    /// <summary>
    /// How far across its reference frame <c>wp:align</c> stands the drawing: 0 at its left, 0.5 in the middle
    /// and 1 at its right. Null for one placed by an offset, or by an alignment that is not read. The position
    /// holds it already, at the size the anchor states.
    /// </summary>
    public double? AlignedAcross { get; init; }

    /// <summary>How far down its reference frame, or its margin strip, as <see cref="AlignedAcross"/>.</summary>
    public double? AlignedDown { get; init; }
}
