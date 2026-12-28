/// <summary>
/// Represents a floating shape, with its fill (a colour, a gradient, a pattern or a picture) and its line.
/// </summary>
sealed class FloatingShapeElement : DocumentElement
{
    /// <summary>
    /// The paragraph this float is anchored to — the ParagraphElement produced by the same
    /// ParseParagraph call, when that call produced one (a shape-only paragraph may not). A
    /// paragraph-relative vertical offset resolves against this paragraph's laid-out top; null falls
    /// back to the flow cursor at emission. Assigned after the paragraph is constructed, so settable.
    /// </summary>
    public ParagraphElement? AnchorParagraph { get; set; }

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

    /// <summary>Whether this shape is behind text (vs in front).</summary>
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

    /// <summary>Fill color (hex RGB without #, e.g. "FF0000" for red). Null if using image fill.</summary>
    public string? FillColorHex { get; init; }

    /// <summary>Fill opacity, 0.0 (fully transparent) to 1.0 (fully opaque). Defaults to 1.0.</summary>
    public double FillAlpha { get; init; } = 1.0;

    /// <summary>Gradient fill. When set, takes precedence over <see cref="FillColorHex"/>.</summary>
    public GradientFill? Gradient { get; init; }

    /// <summary>Pattern fill. When set, takes precedence over <see cref="FillColorHex"/>.</summary>
    public PatternFill? Pattern { get; init; }

    /// <summary>Whether the shape has a fill that is not a picture.</summary>
    public bool HasFill =>
        FillColorHex != null ||
        Gradient != null ||
        Pattern != null;

    /// <summary>
    /// The contours whose bounds a gradient runs over, where they are not the <see cref="Subpaths"/> drawn:
    /// the whole shape's for one of its <see cref="Parts"/>, and the slide's for a shape filled with the
    /// slide's background (<see cref="GradientPlacement.PageOutline"/>).
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? FillOutline { get; init; }

    /// <summary>
    /// True for one of a shape's <see cref="Parts"/> whose <see cref="FillOutline"/> only bounds the gradient:
    /// one that runs out to the outline's edges (<see cref="GradientPath.Outline"/>) runs to the part's own
    /// (<see cref="ShapeLayer.HasOwnEdges"/>).
    /// </summary>
    public bool HasOwnEdges { get; init; }

    /// <summary>Image data for image-filled shapes. Null if using solid color fill.</summary>
    public byte[]? ImageData { get; init; }

    /// <summary>Content type of the image (e.g., "image/jpeg"). Null if using solid color fill.</summary>
    public string? ImageContentType { get; init; }

    /// <summary>Constant transparency on the fill's <c>a:blip</c> (<c>a:alphaModFix</c>) as a
    /// multiplier on the picture's alpha; 1 (the default) draws it opaque.</summary>
    public double ImageOpacity { get; init; } = 1;

    /// <summary>The colour effects of the fill's <c>a:blip</c>, as a picture's are
    /// (<see cref="FloatingImageElement.Recolor"/>). Null when it has none.</summary>
    public ImageRecolor? ImageRecolor { get; init; }

    /// <summary>The part of the fill's picture that shows in the shape's box: its
    /// <c>a:srcRect</c> folded with its <c>a:stretch/a:fillRect</c>. Null when the whole picture is
    /// stretched over the box.</summary>
    public ImageCrop? ImageCrop { get; init; }

    /// <summary>The fill's <c>a:tile</c>: the picture repeats at its own size instead of stretching
    /// over the box. Null for a stretched fill.</summary>
    public ImageTile? ImageTile { get; init; }

    /// <summary>Stroke color for the shape outline (hex RGB, no #). Null when no outline is drawn.</summary>
    public string? LineColorHex { get; init; }

    /// <summary>Stroke width in points. Null when no outline is drawn.</summary>
    public double? LineWidthPoints { get; init; }

    /// <summary>Outline opacity from the line's solid fill (a:alpha), 0..1. Defaults to opaque.</summary>
    public double LineAlpha { get; init; } = 1;

    /// <summary>Preset geometry kind. Currently only differentiates rect vs ellipse for rendering.</summary>
    public PresetShape Preset { get; init; } = PresetShape.Rect;

    /// <summary>
    /// Custom geometry from <c>a:custGeom</c>, as one or more sub-path contours — each a
    /// flattened polyline of points in the unit square (0..1) of the shape's pre-rotation
    /// bounding box. When non-null, takes precedence over <see cref="Preset"/>. A shape with a
    /// fill (<see cref="FillColorHex"/>/<see cref="Gradient"/>) renders these as a filled path
    /// (each contour implicitly closed, nonzero winding unless <see cref="EvenOdd"/>), unless
    /// <see cref="Layers"/> say how; a stroke-only shape
    /// (<see cref="LineColorHex"/> with no fill) strokes them instead — e.g. the thin accent
    /// rules in the Agenda template, which are single two-point line segments. Keeping the
    /// contours separate preserves holes and disjoint pieces — e.g. the outlines in a leaf
    /// cluster — that collapsing every <c>moveTo</c> into one polyline would fuse together with
    /// spurious connector lines. Null for shapes without a custom geometry.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Subpaths { get; init; }

    /// <summary>
    /// True when <see cref="Subpaths"/> fill by the even-odd rule: a metafile's polygons do in its
    /// ALTERNATE fill mode, the one it starts in, and each path of a DrawingML geometry of the shape's own
    /// (<see cref="ShapeLayer.EvenOdd"/>).
    /// </summary>
    public bool EvenOdd { get; init; }

    /// <summary>
    /// True when <see cref="Subpaths"/> came from an <c>a:custGeom</c> with no <c>a:close</c>: the
    /// outline is an open polyline, stroked without the segment back to its start. A fill still
    /// closes it. pebble's agenda slide strokes an open curve around its photo; closed, a straight
    /// line ran back across the picture from its end to its start.
    /// </summary>
    public bool OpenOutline { get; init; }

    /// <summary>Rotation in degrees clockwise around the bounding-box center. 0 = no rotation.</summary>
    public double RotationDegrees { get; init; }

    /// <summary>Whether the shape geometry is flipped horizontally around the bounding-box center.</summary>
    public bool FlipHorizontal { get; init; }

    /// <summary>Whether the shape geometry is flipped vertically around the bounding-box center.</summary>
    public bool FlipVertical { get; init; }

    /// <summary>
    /// Width as a fraction (0..1) of <see cref="WidthRelativeFrom"/>, parsed from
    /// <c>wp14:sizeRelH/wp14:pctWidth</c>. Null when no percentage sizing is present.
    /// </summary>
    public double? WidthPercent { get; init; }

    /// <summary>Reference area for <see cref="WidthPercent"/>.</summary>
    public SizeRelativeFrom WidthRelativeFrom { get; init; } = SizeRelativeFrom.Margin;

    /// <summary>
    /// Height as a fraction (0..1) of <see cref="HeightRelativeFrom"/>, parsed from
    /// <c>wp14:sizeRelV/wp14:pctHeight</c>. Null when no percentage sizing is present.
    /// </summary>
    public double? HeightPercent { get; init; }

    /// <summary>Reference area for <see cref="HeightPercent"/>.</summary>
    public SizeRelativeFrom HeightRelativeFrom { get; init; } = SizeRelativeFrom.Margin;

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
    /// Stroke dash pattern as alternating on/off lengths in MULTIPLES of the line width
    /// (DrawingML's preset-dash convention), or null for a solid stroke.
    /// </summary>
    public IReadOnlyList<double>? LineDashPattern { get; init; }

    /// <summary>
    /// The outline's open ends are round rather than cut square (a chart's line series, drawn a
    /// segment at a time, so the round ends also fill the joins between segments).
    /// </summary>
    public bool RoundCap { get; init; }

    /// <summary>How the outline goes round its corners.</summary>
    public StrokeJoin LineJoin { get; init; }

    /// <summary>
    /// What the shape is painted in when one outline cannot say it (a can, a cube, a pair of brackets, a
    /// geometry of the shape's own): bottom first, over which <see cref="Subpaths"/> stays the outline of the
    /// whole, which is what clips a picture. Null for a shape of one outline, and empty for one that draws
    /// nothing.
    /// </summary>
    public IReadOnlyList<ShapeLayer>? Layers { get; init; }

    /// <summary>
    /// The soft edges and the blur of the shape, of its fill and its line together, as those of a picture
    /// (<see cref="FloatingImageElement.Softening"/>). Null when it has neither.
    /// </summary>
    public ImageSoftening? Softening { get; init; }

    /// <summary>The shadow it casts, null when it casts none.</summary>
    public DrawingShadow? Shadow { get; init; }

    public FloatingShapeElement()
    {
    }

    [SetsRequiredMembers]
    FloatingShapeElement(FloatingShapeElement other)
    {
        AnchorParagraph = other.AnchorParagraph;
        WidthPoints = other.WidthPoints;
        HeightPoints = other.HeightPoints;
        HorizontalPositionPoints = other.HorizontalPositionPoints;
        VerticalPositionPoints = other.VerticalPositionPoints;
        HorizontalAnchor = other.HorizontalAnchor;
        VerticalAnchor = other.VerticalAnchor;
        BehindText = other.BehindText;
        RelativeHeight = other.RelativeHeight;
        LayoutInCell = other.LayoutInCell;
        CellAnchorParagraphIndex = other.CellAnchorParagraphIndex;
        FillColorHex = other.FillColorHex;
        FillAlpha = other.FillAlpha;
        Gradient = other.Gradient;
        Pattern = other.Pattern;
        FillOutline = other.FillOutline;
        HasOwnEdges = other.HasOwnEdges;
        ImageData = other.ImageData;
        ImageContentType = other.ImageContentType;
        ImageOpacity = other.ImageOpacity;
        ImageRecolor = other.ImageRecolor;
        ImageCrop = other.ImageCrop;
        ImageTile = other.ImageTile;
        LineColorHex = other.LineColorHex;
        LineWidthPoints = other.LineWidthPoints;
        LineAlpha = other.LineAlpha;
        Preset = other.Preset;
        Subpaths = other.Subpaths;
        EvenOdd = other.EvenOdd;
        OpenOutline = other.OpenOutline;
        RotationDegrees = other.RotationDegrees;
        FlipHorizontal = other.FlipHorizontal;
        FlipVertical = other.FlipVertical;
        WidthPercent = other.WidthPercent;
        WidthRelativeFrom = other.WidthRelativeFrom;
        HeightPercent = other.HeightPercent;
        HeightRelativeFrom = other.HeightRelativeFrom;
        HorizontalPositionPercent = other.HorizontalPositionPercent;
        VerticalPositionPercent = other.VerticalPositionPercent;
        VerticalStrip = other.VerticalStrip;
        LineDashPattern = other.LineDashPattern;
        RoundCap = other.RoundCap;
        LineJoin = other.LineJoin;
        Layers = other.Layers;
        Softening = other.Softening;
        Shadow = other.Shadow;
        NotPrinted = other.NotPrinted;
    }

    /// <summary>
    /// The shapes that are painted for this one, bottom first: itself, or one for each of its
    /// <see cref="Layers"/> that its fill or its line shows.
    /// </summary>
    public IReadOnlyList<FloatingShapeElement> Parts()
    {
        if (Layers == null)
        {
            return [this];
        }

        var parts = new List<FloatingShapeElement>(Layers.Count);
        foreach (var layer in Layers)
        {
            var filled = layer.Filled && HasFill;
            var stroked = layer.Stroked && LineColorHex != null;
            if (!filled &&
                !stroked)
            {
                continue;
            }

            parts.Add(new(this)
            {
                Layers = null,
                Subpaths = layer.Subpaths,
                FillOutline = FillOutline ?? Subpaths,
                HasOwnEdges = FillOutline == null && layer.HasOwnEdges,
                EvenOdd = layer.EvenOdd,
                OpenOutline = layer.Open,
                FillColorHex = filled ? FillColorHex?.Shaded(layer.Shade) : null,
                Gradient = filled ? Gradient?.Shaded(layer.Shade) : null,
                Pattern = filled ? Pattern?.Shaded(layer.Shade) : null,
                LineColorHex = stroked ? LineColorHex : null
            });
        }

        return parts;
    }

    /// <summary>
    /// The shape as it is stroked: a box of no height, or no width, is the line it holds, which has two ends and
    /// no corners, and a dashed box or ellipse is its contour, which has a beginning. For what draws it: the layout
    /// places the shape itself, which is how the HTML export finds one.
    /// </summary>
    public FloatingShapeElement Stroked()
    {
        if (Subpaths != null)
        {
            return this;
        }

        if (Preset != PresetShape.Rect ||
            WidthPoints > 0 == HeightPoints > 0)
        {
            return LineColorHex != null && LineDashPattern != null ? Contoured() : this;
        }

        return new(this)
        {
            Subpaths = [[(0, 0), (1, 1)]],
            OpenOutline = true
        };
    }

    /// <summary>The <see cref="LineJoin"/> as SVG says it, or nothing for an outline with no corner to say it of.</summary>
    public string SvgLineJoin =>
        Subpaths == null
            ? Preset == PresetShape.Ellipse ? "" : LineJoin.SvgBoxAttributes
            : Subpaths.Any(_ => _.Count > 2)
                ? LineJoin.SvgAttributes
                : "";

    /// <summary>The shape with its line alone, as it is drawn over the picture that fills it.</summary>
    public FloatingShapeElement Unfilled() =>
        new(this)
        {
            FillColorHex = null,
            Gradient = null,
            Pattern = null,
            ImageData = null,
            ImageTile = null
        };

    /// <summary>
    /// The shape as it is in its shadow, all of it in one colour and so opaque, and as large, or null where that
    /// takes pixels (<see cref="SoftPictures"/>): one softened, one whose picture or gradient may be clear in
    /// places, and one whose line and fill would show through one another.
    /// </summary>
    public FloatingShapeElement? InOneColor(string colorHex, double alpha, double width, double height)
    {
        var isFilled = HasFill || ImageData != null;
        var fillAlpha = ImageData != null ? ImageOpacity : Gradient != null || Pattern != null ? 1 : FillAlpha;
        if (Softening != null ||
            ImageData != null && ImageContentType != "image/jpeg" ||
            Gradient?.AllStops.Any(_ => _.Alpha < 1) == true ||
            Pattern is {ForeAlpha: < 1} or {BackAlpha: < 1} ||
            isFilled && LineColorHex != null && alpha * Math.Min(fillAlpha, LineAlpha) < 1)
        {
            return null;
        }

        return new(this)
        {
            WidthPoints = width,
            HeightPoints = height,
            FillColorHex = isFilled ? colorHex : null,
            FillAlpha = fillAlpha * alpha,
            Gradient = null,
            Pattern = null,
            ImageData = null,
            ImageTile = null,
            LineColorHex = LineColorHex == null ? null : colorHex,
            LineAlpha = LineAlpha * alpha,
            Layers = Layers?.Select(_ => _ with {Shade = 0}).ToList(),
            Shadow = null
        };
    }

    /// <summary>The shape with this shadow.</summary>
    public FloatingShapeElement Shadowed(DrawingShadow? shadow) =>
        shadow == null
            ? this
            : new(this)
            {
                Shadow = shadow
            };

    /// <summary>The shape with these soft edges and this blur.</summary>
    public FloatingShapeElement Softened(ImageSoftening? softening) =>
        softening == null
            ? this
            : new(this)
            {
                Softening = softening
            };

    /// <summary>
    /// The shape over a box of this size, whose picture's tiles are laid from the point
    /// <paramref name="across"/> to the left of it and <paramref name="down"/> above.
    /// </summary>
    public FloatingShapeElement Over(double width, double height, double across = 0, double down = 0) =>
        new(this)
        {
            WidthPoints = width,
            HeightPoints = height,
            ImageTile = ImageTile == null
                ? null
                : ImageTile with
                {
                    OffsetXPoints = ImageTile.OffsetXPoints - across,
                    OffsetYPoints = ImageTile.OffsetYPoints - down
                }
        };

    /// <summary>
    /// The shape with its preset box as <see cref="Subpaths"/>, for a painter that turns the outline and not
    /// what it draws it on: a gradient and a pattern have a place on the page of their own. It begins where Word 16
    /// begins to dash it, and goes the same way: a box at its top left corner and an ellipse at its left, clockwise,
    /// both mirrored with the shape (its XPS, 2026-12-28).
    /// </summary>
    public FloatingShapeElement Contoured()
    {
        if (Subpaths != null)
        {
            return this;
        }

        return new(this)
        {
            Subpaths = Preset == PresetShape.Ellipse ? ellipse : box
        };
    }

    static readonly IReadOnlyList<IReadOnlyList<(double X, double Y)>> box = [[(0, 0), (1, 0), (1, 1), (0, 1)]];

    static readonly IReadOnlyList<IReadOnlyList<(double X, double Y)>> ellipse =
    [
        [
            .. Enumerable.Range(0, 256)
                .Select(_ => (0.5 - 0.5 * Math.Cos(2 * Math.PI * _ / 256), 0.5 - 0.5 * Math.Sin(2 * Math.PI * _ / 256)))
        ]
    ];

    /// <summary>
    /// Copy re-anchored at an absolute page position — used by the table renderer to place
    /// a cell-attached float against its cell's resolved rectangle (layoutInCell semantics).
    /// Percent positioning is cleared (the absolute coordinates already resolved it); every
    /// other member is preserved.
    /// </summary>
    public FloatingShapeElement WithAbsolutePosition(double x, double y) =>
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
}

/// <summary>Preset geometry kinds we render. Anything outside this enum falls back to Rect.</summary>
enum PresetShape
{
    Rect,
    Ellipse
}
