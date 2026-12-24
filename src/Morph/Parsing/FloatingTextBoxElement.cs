/// <summary>
/// Represents a floating/positioned text box (shape with text content).
/// </summary>
sealed class FloatingTextBoxElement : DocumentElement
{
    /// <summary>
    /// The paragraph this text box is anchored to, as <see cref="FloatingShapeElement.AnchorParagraph"/>:
    /// a paragraph-relative offset resolves against its laid-out top, and the box waits for it with the
    /// shapes of the same drawing, so a group's text box keeps its place in the group's paint order.
    /// </summary>
    public ParagraphElement? AnchorParagraph { get; set; }

    /// <summary>Text content of the text box.</summary>
    public required IReadOnlyList<DocumentElement> Content { get; init; }

    /// <summary>Width in points.</summary>
    public required double WidthPoints { get; init; }

    /// <summary>Height in points.</summary>
    public required double HeightPoints { get; init; }

    /// <summary>Horizontal position in points from the anchor reference.</summary>
    public double HorizontalPositionPoints { get; init; }

    /// <summary>Vertical position in points from the anchor reference.</summary>
    public double VerticalPositionPoints { get; init; }

    /// <summary>What the horizontal position is relative to.</summary>
    public HorizontalAnchor HorizontalAnchor { get; init; } = HorizontalAnchor.Column;

    /// <summary>What the vertical position is relative to.</summary>
    public VerticalAnchor VerticalAnchor { get; init; } = VerticalAnchor.Paragraph;

    /// <summary>How text wraps around this text box.</summary>
    public WrapType WrapType { get; init; } = WrapType.None;

    /// <summary>Which side of the box the text wraps on (wp:wrapSquare @wrapText), as a picture's does.</summary>
    public WrapTextSide WrapTextSide { get; init; } = WrapTextSide.BothSides;

    /// <summary>The clearance between the box and the text wrapped round it, in points (wp:anchor @distL etc.).</summary>
    public double WrapDistanceLeftPoints { get; init; }

    /// <inheritdoc cref="WrapDistanceLeftPoints"/>
    public double WrapDistanceTopPoints { get; init; }

    /// <inheritdoc cref="WrapDistanceLeftPoints"/>
    public double WrapDistanceRightPoints { get; init; }

    /// <inheritdoc cref="WrapDistanceLeftPoints"/>
    public double WrapDistanceBottomPoints { get; init; }

    /// <summary>
    /// True for a Word text box of fixed size (no <c>wps:bodyPr/a:spAutoFit</c>), which hides the lines
    /// that fall below it — cards/02's code box holds an 18pt empty paragraph and then the code, which
    /// lands wholly below the 26pt box and is not shown. A slide's text box shows its overflow.
    /// </summary>
    public bool HidesOverflow { get; init; }

    /// <summary>
    /// True for a Word text box that resizes to its text (<c>wps:bodyPr/a:spAutoFit</c>): Word's box is as tall
    /// as its content and insets, whatever extent the file declares. Only aligning the box in a margin strip
    /// reads it (<c>Fragmenter.ResolveBandImages</c>); the box is still drawn at its declared extent.
    /// </summary>
    public bool FitsText { get; init; }

    /// <summary>
    /// True for a Word text box whose text does not wrap (<c>wps:bodyPr/@wrap="none"</c>): the box is as wide
    /// as its longest line, whatever width the file declares (<c>Fragmenter.Unwrapped</c>).
    /// </summary>
    public bool NoWrap { get; init; }

    /// <summary>Whether this text box is behind text (vs in front).</summary>
    public bool BehindText { get; init; }

    /// <summary>Word z-order (<c>wp:anchor@relativeHeight</c>): floating drawings draw in
    /// ascending order of this value within a batch.</summary>
    public uint RelativeHeight { get; init; }

    /// <summary>Whether cell-anchored positioning resolves against the anchor cell's frame
    /// (<c>wp:anchor@layoutInCell</c>, default true).</summary>
    public bool LayoutInCell { get; init; } = true;

    /// <summary>
    /// Ordinal of the anchor paragraph within the owning cell's flow content (index into
    /// <c>TableCell.Content</c> counting paragraphs), recorded when the float is detached into
    /// <c>TableCell.Floats</c>. Paragraph-relative vertical anchors resolve against that
    /// paragraph's laid-out position; −1 when unknown (falls back to the cell top).
    /// </summary>
    public int CellAnchorParagraphIndex { get; init; } = -1;

    /// <summary>
    /// Where the text stands up and down the box (<c>a:bodyPr/@anchor</c>). Read for a sheet's shapes
    /// only so far; a Word or slide text box keeps its text at the top.
    /// </summary>
    public CellVerticalAlignment VerticalAlignment { get; init; } = CellVerticalAlignment.Top;

    /// <summary>
    /// Text too tall for the box still stands by <see cref="VerticalAlignment"/>: centred text hangs over both
    /// ends of the box and bottom text over its top, as PowerPoint 16 draws them (probed 2026-12-24) and Excel
    /// does (the 23pt labels of inventory-list-accessibility-guide's buttons). Not read for a Word text box,
    /// whose text then starts at the top.
    /// </summary>
    public bool AnchorsOverflow { get; init; }

    /// <summary>Background color (hex). Null for transparent.</summary>
    public string? BackgroundColorHex { get; init; }

    /// <summary>
    /// The background's opacity (<c>a:alpha</c>), 0..1. lines' title slide stands its title on
    /// <c>tx1</c> at 40% over the photo: opaque, it blacked the photo out.
    /// </summary>
    public double BackgroundAlpha { get; init; } = 1;

    /// <summary>
    /// The background's gradient (<c>a:gradFill</c>), over <see cref="BackgroundColorHex"/>.
    /// </summary>
    public GradientFill? Gradient { get; init; }

    /// <summary>The background's pattern (<c>a:pattFill</c>), over <see cref="BackgroundColorHex"/>.</summary>
    public PatternFill? Pattern { get; init; }

    /// <summary>What the gradient runs over, as <see cref="FloatingShapeElement.FillOutline"/>.</summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? FillOutline { get; init; }

    /// <summary>Outline color as 6-digit hex (a:ln solid fill). Null = no outline.</summary>
    public string? LineColorHex { get; init; }

    /// <summary>Outline width in points. 0 = no outline.</summary>
    public double LineWidthPoints { get; init; }

    /// <summary>Outline opacity from the line's solid fill (a:alpha), 0..1. Defaults to opaque.</summary>
    public double LineAlpha { get; init; } = 1;

    /// <summary>The outline's dashes, as <see cref="FloatingShapeElement.LineDashPattern"/>.</summary>
    public IReadOnlyList<double>? LineDashPattern { get; init; }

    /// <summary>The outline's dashes end round, as <see cref="FloatingShapeElement.RoundCap"/>.</summary>
    public bool RoundCap { get; init; }

    /// <summary>
    /// Outline contours when the shape is richer than a rectangle — an <c>a:custGeom</c> or a
    /// built preset (roundRect ticket outlines, plaque frames, …) — normalized to the unit
    /// square exactly like <see cref="FloatingShapeElement.Subpaths"/>. The fill and outline
    /// draw these; the text content still lays out in the rectangular box.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Subpaths { get; init; }

    /// <summary>What the box is painted in when one outline cannot say it, as <see cref="FloatingShapeElement.Layers"/>.</summary>
    public IReadOnlyList<ShapeLayer>? Layers { get; init; }

    /// <summary>Rotation in degrees (clockwise). 0 = no rotation.</summary>
    public double RotationDegrees { get; init; }

    /// <summary>
    /// The text rect's insets from the box (<c>wps:bodyPr</c>'s <c>lIns</c> / <c>tIns</c> / <c>rIns</c> /
    /// <c>bIns</c>), and what its geometry and its line keep clear besides
    /// (<c>PresetShapeGeometry.TextInsets</c>). Zero, the default, sets the content on the box's edge, as a Word
    /// text box in a group still is.
    /// </summary>
    public WordArtInsets Insets { get; init; }

    /// <summary>
    /// The columns the text runs in (<c>a:bodyPr/@numCol</c>), filled one after another down to the
    /// text rect's foot, with <see cref="ColumnSpacingPoints"/> (<c>@spcCol</c>) between them.
    /// </summary>
    public int Columns { get; init; } = 1;

    /// <summary>The gap between <see cref="Columns"/>, in points.</summary>
    public double ColumnSpacingPoints { get; init; }

    /// <summary>
    /// Horizontal position as a fraction (0..1) of the anchor reference frame, parsed from
    /// <c>wp14:pctPosHOffset</c>. When set, overrides <see cref="HorizontalPositionPoints"/>.
    /// </summary>
    public double? HorizontalPositionPercent { get; init; }

    /// <summary>
    /// Vertical position as a fraction (0..1) of the anchor reference frame, parsed from
    /// <c>wp14:pctPosVOffset</c>. When set, overrides <see cref="VerticalPositionPoints"/>.
    /// </summary>
    public double? VerticalPositionPercent { get; init; }

    /// <summary>
    /// The margin strip the float positions against (<c>topMargin</c> / <c>bottomMargin</c>), resolved with the
    /// page's bands (<see cref="MarginStrip"/>); null for any other reference.
    /// </summary>
    public MarginStrip? VerticalStrip { get; init; }

    /// <summary>
    /// The box behind the text as a shape of its own, or null when it has neither fill nor outline.
    /// </summary>
    public FloatingShapeElement? Chrome()
    {
        if (BackgroundColorHex == null &&
            Gradient == null &&
            Pattern == null &&
            LineColorHex == null)
        {
            return null;
        }

        return new()
        {
            WidthPoints = WidthPoints,
            HeightPoints = HeightPoints,
            HorizontalPositionPoints = HorizontalPositionPoints,
            VerticalPositionPoints = VerticalPositionPoints,
            HorizontalAnchor = HorizontalAnchor,
            VerticalAnchor = VerticalAnchor,
            HorizontalPositionPercent = HorizontalPositionPercent,
            VerticalPositionPercent = VerticalPositionPercent,
            BehindText = BehindText,
            FillColorHex = BackgroundColorHex,
            FillAlpha = BackgroundAlpha,
            Gradient = Gradient,
            Pattern = Pattern,
            FillOutline = FillOutline,
            LineColorHex = LineColorHex,
            LineWidthPoints = LineWidthPoints > 0 ? LineWidthPoints : null,
            LineAlpha = LineAlpha,
            LineDashPattern = LineDashPattern,
            RoundCap = RoundCap,
            Subpaths = Subpaths,
            Layers = Layers,
            RotationDegrees = RotationDegrees
        };
    }

    /// <summary>
    /// Copy re-anchored at an absolute page position — used by the table renderer to place
    /// a cell-attached float against its cell's resolved rectangle (layoutInCell semantics).
    /// Percent positioning is cleared (the absolute coordinates already resolved it); every
    /// other member is preserved.
    /// </summary>
    public FloatingTextBoxElement WithAbsolutePosition(double x, double y) =>
        new()
        {
            HorizontalAnchor = HorizontalAnchor.Page,
            HorizontalPositionPoints = x,
            VerticalAnchor = VerticalAnchor.Page,
            VerticalPositionPoints = y,
            CellAnchorParagraphIndex = CellAnchorParagraphIndex,
            Content = Content,
            HidesOverflow = HidesOverflow,
            FitsText = FitsText,
            NoWrap = NoWrap,
            WidthPoints = WidthPoints,
            HeightPoints = HeightPoints,
            WrapType = WrapType,
            WrapTextSide = WrapTextSide,
            WrapDistanceLeftPoints = WrapDistanceLeftPoints,
            WrapDistanceTopPoints = WrapDistanceTopPoints,
            WrapDistanceRightPoints = WrapDistanceRightPoints,
            WrapDistanceBottomPoints = WrapDistanceBottomPoints,
            BehindText = BehindText,
            RelativeHeight = RelativeHeight,
            LayoutInCell = LayoutInCell,
            BackgroundColorHex = BackgroundColorHex,
            BackgroundAlpha = BackgroundAlpha,
            Gradient = Gradient,
            Pattern = Pattern,
            FillOutline = FillOutline,
            LineColorHex = LineColorHex,
            LineWidthPoints = LineWidthPoints,
            LineAlpha = LineAlpha,
            LineDashPattern = LineDashPattern,
            RoundCap = RoundCap,
            Subpaths = Subpaths,
            Layers = Layers,
            RotationDegrees = RotationDegrees,
            Insets = Insets,
            Columns = Columns,
            ColumnSpacingPoints = ColumnSpacingPoints,
            VerticalAlignment = VerticalAlignment,
            AnchorsOverflow = AnchorsOverflow
        };

    /// <summary>This box holding other content: the same, its page fields read (<c>Fragmenter.Flow.MapPageFields</c>).</summary>
    public FloatingTextBoxElement WithContent(IReadOnlyList<DocumentElement> content) =>
        Copy(content, WidthPoints);

    /// <summary>This box at another width.</summary>
    public FloatingTextBoxElement WithWidth(double widthPoints) =>
        Copy(Content, widthPoints);

    FloatingTextBoxElement Copy(IReadOnlyList<DocumentElement> content, double widthPoints) =>
        new()
        {
            AnchorParagraph = AnchorParagraph,
            Content = content,
            WidthPoints = widthPoints,
            HeightPoints = HeightPoints,
            HorizontalPositionPoints = HorizontalPositionPoints,
            VerticalPositionPoints = VerticalPositionPoints,
            HorizontalAnchor = HorizontalAnchor,
            VerticalAnchor = VerticalAnchor,
            HorizontalPositionPercent = HorizontalPositionPercent,
            VerticalPositionPercent = VerticalPositionPercent,
            VerticalStrip = VerticalStrip,
            CellAnchorParagraphIndex = CellAnchorParagraphIndex,
            AnchorsOverflow = AnchorsOverflow,
            HidesOverflow = HidesOverflow,
            FitsText = FitsText,
            NoWrap = NoWrap,
            WrapType = WrapType,
            WrapTextSide = WrapTextSide,
            WrapDistanceLeftPoints = WrapDistanceLeftPoints,
            WrapDistanceTopPoints = WrapDistanceTopPoints,
            WrapDistanceRightPoints = WrapDistanceRightPoints,
            WrapDistanceBottomPoints = WrapDistanceBottomPoints,
            BehindText = BehindText,
            RelativeHeight = RelativeHeight,
            LayoutInCell = LayoutInCell,
            VerticalAlignment = VerticalAlignment,
            BackgroundColorHex = BackgroundColorHex,
            BackgroundAlpha = BackgroundAlpha,
            Gradient = Gradient,
            Pattern = Pattern,
            FillOutline = FillOutline,
            LineColorHex = LineColorHex,
            LineWidthPoints = LineWidthPoints,
            LineAlpha = LineAlpha,
            LineDashPattern = LineDashPattern,
            RoundCap = RoundCap,
            Subpaths = Subpaths,
            Layers = Layers,
            RotationDegrees = RotationDegrees,
            Insets = Insets,
            Columns = Columns,
            ColumnSpacingPoints = ColumnSpacingPoints
        };
}
