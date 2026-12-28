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
    /// True for a Word text box of fixed size (no <c>wps:bodyPr/a:spAutoFit</c>), whose text is drawn only
    /// inside its text rectangle, cut through a line that crosses it: cards/02's code box holds an 18pt empty
    /// paragraph and then the code, which lands wholly below the 26pt box and is not shown. A slide's text
    /// box shows its overflow.
    /// </summary>
    public bool HidesOverflow { get; init; }

    /// <summary>
    /// How far past the start and the end of its text rectangle's lines a box that hides its overflow still
    /// shows them, in points: its body's side insets (<c>lIns</c>, <c>rIns</c>), whichever way the text runs.
    /// </summary>
    public (double Start, double End) SideRoom { get; init; }

    /// <summary>
    /// True for a Word text box that resizes to its text (<c>wps:bodyPr/a:spAutoFit</c>): it is as deep as its
    /// text and insets, whatever extent the file declares (<see cref="TextBoxSize"/>).
    /// </summary>
    public bool FitsText { get; init; }

    /// <summary>
    /// True for a Word text box whose text does not wrap (<c>wps:bodyPr/@wrap="none"</c>): the box is as wide
    /// as its longest line, whatever width the file declares (<see cref="TextBoxSize"/>).
    /// </summary>
    public bool NoWrap { get; init; }

    /// <summary>
    /// The shape of a box that takes its size from its text, where that says more than the box itself.
    /// </summary>
    public TextBoxGeometry? Geometry { get; init; }

    /// <summary>
    /// Whether the box is one shape of a group, whose place in the group nothing about its own text changes.
    /// </summary>
    public bool InGroup { get; init; }

    /// <summary>What the box alone is aligned by across (<see cref="AnchorPositioning.AlignedAcross"/>).</summary>
    public double? AlignedAcross { get; init; }

    /// <summary>What the box alone is aligned by down the page or its margin strip.</summary>
    public double? AlignedDown { get; init; }

    /// <summary>Whether it is aligned rather than placed by an offset, one way or the other.</summary>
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

    /// <summary>Where the text stands up and down the box (<c>a:bodyPr/@anchor</c>).</summary>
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

    /// <summary>The picture the background is filled with (<c>a:blipFill</c>). Null for any other fill.</summary>
    public PictureFill? Picture { get; init; }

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

    /// <summary>How the outline goes round its corners.</summary>
    public StrokeJoin LineJoin { get; init; }

    /// <summary>
    /// Outline contours when the shape is richer than a rectangle — an <c>a:custGeom</c> or a
    /// built preset (roundRect ticket outlines, plaque frames, …) — normalized to the unit
    /// square exactly like <see cref="FloatingShapeElement.Subpaths"/>. The fill and outline
    /// draw these; the text content still lays out in the rectangular box.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Subpaths { get; init; }

    /// <summary>What the box is painted in when one outline cannot say it, as <see cref="FloatingShapeElement.Layers"/>.</summary>
    public IReadOnlyList<ShapeLayer>? Layers { get; init; }

    /// <summary>The soft edges and the blur of the box, as <see cref="FloatingShapeElement.Softening"/>. Its
    /// text has none (Word 16 and PowerPoint 16, 2026-12-24).</summary>
    public ImageSoftening? Softening { get; init; }

    /// <summary>The shadow the box casts, as <see cref="FloatingShapeElement.Shadow"/>; its text casts none.</summary>
    public DrawingShadow? Shadow { get; init; }

    /// <summary>Rotation in degrees (clockwise). 0 = no rotation.</summary>
    public double RotationDegrees { get; init; }

    /// <summary>Whether the box is drawn mirrored left to right, which its text is not.</summary>
    public bool FlipHorizontal { get; init; }

    /// <summary>Whether the box is drawn upside down; its text is turned half round (<see cref="TextRotationDegrees"/>).</summary>
    public bool FlipVertical { get; init; }

    /// <summary>How far the text is turned about the box's middle, before <see cref="Direction"/>.</summary>
    public double TextRotationDegrees =>
        FlipVertical ? RotationDegrees + 180 : RotationDegrees;

    /// <summary>
    /// Whether the box is turned nearer a quarter round than upright, which is when Word goes by the box as it
    /// is seen, as wide as it is tall.
    /// </summary>
    public bool IsQuarterTurned =>
        !BoxStaysUnturned &&
        WrapArea.IsQuarterTurned(RotationDegrees);

    /// <summary>
    /// Whether Word goes by its box unturned at any angle, as <see cref="WrapArea.BoxStaysUnturned"/>.
    /// </summary>
    public bool BoxStaysUnturned { get; init; }

    /// <summary>
    /// The box that text goes round, from this one's corner: the one seen, for one turned a quarter, and
    /// otherwise the box unturned. Word-probed (2026-12-24, a 200 by 60pt box wrapped square and top and
    /// bottom): at 90 and 270 degrees the text left a hole 60pt wide and 200pt tall about the box's middle, and
    /// at 30 the hole it left at none.
    /// </summary>
    public (double Left, double Top, double Width, double Height) Frame =>
        IsQuarterTurned
            ? ((WidthPoints - HeightPoints) / 2, (HeightPoints - WidthPoints) / 2, HeightPoints, WidthPoints)
            : (0, 0, WidthPoints, HeightPoints);

    /// <summary>Which way the text runs.</summary>
    public TextBoxDirection Direction { get; init; }

    /// <summary>
    /// The text rect's insets from the box (<c>wps:bodyPr</c>'s <c>lIns</c> / <c>tIns</c> / <c>rIns</c> /
    /// <c>bIns</c>), and what its geometry and its line keep clear besides
    /// (<c>PresetShapeGeometry.TextInsets</c>). Zero, the default, sets the content on the box's edge.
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

    public FloatingTextBoxElement()
    {
    }

    [SetsRequiredMembers]
    FloatingTextBoxElement(FloatingTextBoxElement other)
    {
        AnchorParagraph = other.AnchorParagraph;
        Content = other.Content;
        WidthPoints = other.WidthPoints;
        HeightPoints = other.HeightPoints;
        HorizontalPositionPoints = other.HorizontalPositionPoints;
        VerticalPositionPoints = other.VerticalPositionPoints;
        HorizontalAnchor = other.HorizontalAnchor;
        VerticalAnchor = other.VerticalAnchor;
        WrapType = other.WrapType;
        WrapTextSide = other.WrapTextSide;
        WrapDistanceLeftPoints = other.WrapDistanceLeftPoints;
        WrapDistanceTopPoints = other.WrapDistanceTopPoints;
        WrapDistanceRightPoints = other.WrapDistanceRightPoints;
        WrapDistanceBottomPoints = other.WrapDistanceBottomPoints;
        HidesOverflow = other.HidesOverflow;
        SideRoom = other.SideRoom;
        FitsText = other.FitsText;
        NoWrap = other.NoWrap;
        Geometry = other.Geometry;
        InGroup = other.InGroup;
        BoxStaysUnturned = other.BoxStaysUnturned;
        AlignedAcross = other.AlignedAcross;
        AlignedDown = other.AlignedDown;
        BehindText = other.BehindText;
        RelativeHeight = other.RelativeHeight;
        LayoutInCell = other.LayoutInCell;
        CellAnchorParagraphIndex = other.CellAnchorParagraphIndex;
        VerticalAlignment = other.VerticalAlignment;
        AnchorsOverflow = other.AnchorsOverflow;
        BackgroundColorHex = other.BackgroundColorHex;
        BackgroundAlpha = other.BackgroundAlpha;
        Gradient = other.Gradient;
        Pattern = other.Pattern;
        Picture = other.Picture;
        FillOutline = other.FillOutline;
        LineColorHex = other.LineColorHex;
        LineWidthPoints = other.LineWidthPoints;
        LineAlpha = other.LineAlpha;
        LineDashPattern = other.LineDashPattern;
        RoundCap = other.RoundCap;
        LineJoin = other.LineJoin;
        Subpaths = other.Subpaths;
        Layers = other.Layers;
        Softening = other.Softening;
        Shadow = other.Shadow;
        RotationDegrees = other.RotationDegrees;
        FlipHorizontal = other.FlipHorizontal;
        FlipVertical = other.FlipVertical;
        Direction = other.Direction;
        Insets = other.Insets;
        Columns = other.Columns;
        ColumnSpacingPoints = other.ColumnSpacingPoints;
        HorizontalPositionPercent = other.HorizontalPositionPercent;
        VerticalPositionPercent = other.VerticalPositionPercent;
        VerticalStrip = other.VerticalStrip;
        NotPrinted = other.NotPrinted;
        Group = other.Group;
    }

    /// <summary>
    /// The box behind the text as a shape of its own, or null when it has neither fill nor outline.
    /// </summary>
    public FloatingShapeElement? Chrome()
    {
        if (BackgroundColorHex == null &&
            Gradient == null &&
            Pattern == null &&
            Picture == null &&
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
            ImageData = Picture?.Data,
            ImageContentType = Picture?.ContentType,
            ImageOpacity = Picture?.Opacity ?? 1,
            ImageCrop = Picture?.Crop,
            ImageTile = Picture?.Tile,
            ImageRecolor = Picture?.Recolor,
            LineColorHex = LineColorHex,
            LineWidthPoints = LineWidthPoints > 0 ? LineWidthPoints : null,
            LineAlpha = LineAlpha,
            LineDashPattern = LineDashPattern,
            RoundCap = RoundCap,
            LineJoin = LineJoin,
            Subpaths = Subpaths,
            Layers = Layers,
            Softening = Softening,
            Shadow = Shadow,
            RotationDegrees = RotationDegrees,
            FlipHorizontal = FlipHorizontal,
            FlipVertical = FlipVertical
        };
    }

    /// <summary>
    /// Copy re-anchored at an absolute page position — used by the table renderer to place
    /// a cell-attached float against its cell's resolved rectangle (layoutInCell semantics).
    /// Percent positioning is cleared (the absolute coordinates already resolved it); every
    /// other member is preserved.
    /// </summary>
    public FloatingTextBoxElement WithAbsolutePosition(double x, double y) =>
        new(this)
        {
            AnchorParagraph = null,
            HorizontalAnchor = HorizontalAnchor.Page,
            HorizontalPositionPoints = x,
            HorizontalPositionPercent = null,
            VerticalAnchor = VerticalAnchor.Page,
            VerticalPositionPoints = y,
            VerticalPositionPercent = null,
            VerticalStrip = null
        };

    /// <summary>This box holding other content: the same, its page fields read (<c>Fragmenter.Flow.MapPageFields</c>).</summary>
    public FloatingTextBoxElement WithContent(IReadOnlyList<DocumentElement> content) =>
        new(this)
        {
            Content = content
        };

    /// <summary>
    /// This box at another size and where that leaves it (<see cref="TextBoxSize"/>), its alignment accounted for.
    /// </summary>
    /// <param name="box">Its place, as <see cref="HorizontalPositionPoints"/> and <see cref="VerticalPositionPoints"/>, and its size.</param>
    /// <param name="strip">The margin strip it stands in, which aligns it by its height.</param>
    public FloatingTextBoxElement Sized((double X, double Y, double Width, double Height) box, MarginStrip? strip) =>
        new(this)
        {
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            VerticalStrip = strip,
            AlignedAcross = null,
            AlignedDown = null
        };

    /// <summary>This box as one that keeps the size it has.</summary>
    public FloatingTextBoxElement Settled() =>
        new(this)
        {
            FitsText = false,
            NoWrap = false
        };

    /// <summary>This box in the outline its geometry has at its size.</summary>
    /// <param name="insets">What it keeps clear of its text there.</param>
    /// <param name="subpaths">Its outline.</param>
    /// <param name="layers">What it is painted in where one outline cannot say it.</param>
    public FloatingTextBoxElement Outlined(WordArtInsets insets, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths, IReadOnlyList<ShapeLayer>? layers) =>
        new(this)
        {
            Insets = insets,
            Subpaths = subpaths,
            Layers = layers
        };
}
