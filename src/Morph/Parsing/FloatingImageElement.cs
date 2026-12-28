/// <summary>
/// Represents a floating/anchored image positioned relative to page or paragraph.
/// </summary>
sealed class FloatingImageElement : DocumentElement
{
    /// <summary>
    /// The paragraph this float is anchored to — the ParagraphElement produced by the same
    /// ParseParagraph call, when that call produced one (a shape-only paragraph may not). A
    /// paragraph-relative vertical offset resolves against this paragraph's laid-out top; null falls
    /// back to the flow cursor at emission. Assigned after the paragraph is constructed, so settable.
    /// </summary>
    public ParagraphElement? AnchorParagraph { get; set; }

    /// <summary>
    /// Where the picture's drawing is in the package, as <see cref="Run.Source"/> says where text is:
    /// the ordinal of its <c>w:r</c> and its place in it. Stamped only under captureSources, for the
    /// viewer, which finds a picture on the page by its <see cref="ImageData"/> and edits it here.
    /// </summary>
    public RunSource? Source { get; init; }

    public required byte[] ImageData { get; init; }
    public required double WidthPoints { get; init; }
    public required double HeightPoints { get; init; }
    public string? ContentType { get; init; }

    /// <summary>
    /// The drawing a metafile picture (an OLE object's EMF or WMF preview) plays into
    /// (<see cref="MetafileReader"/>), which layout composes into the picture's box in place of
    /// <see cref="ImageData"/>. Null for every other picture.
    /// </summary>
    public MetafileDrawing? Metafile { get; init; }

    /// <summary>Alt text from <c>wp:docPr</c> / <c>pic:cNvPr</c> (@descr, else @title). Null when
    /// the source supplies none. The text exporters surface it as the image's alt / caption.</summary>
    public string? Description { get; init; }

    /// <summary>
    /// The raster Office saved beside the picture when <see cref="ContentType"/> is "image/svg+xml".
    /// The painters draw the SVG itself (<see cref="SvgDrawing"/>) and fall back to this only for a
    /// document the SVG reader gives up. Null for a raster picture, and for the PowerPoint pictures
    /// that are stored as SVG alone.
    /// </summary>
    public byte[]? RasterFallbackData { get; init; }

    public string? RasterFallbackContentType { get; init; }

    /// <summary>Horizontal position in points from the anchor reference.</summary>
    public double HorizontalPositionPoints { get; init; }

    /// <summary>Vertical position in points from the anchor reference.</summary>
    public double VerticalPositionPoints { get; init; }

    /// <summary>What the horizontal position is relative to.</summary>
    public HorizontalAnchor HorizontalAnchor { get; init; } = HorizontalAnchor.Column;

    /// <summary>What the vertical position is relative to.</summary>
    public VerticalAnchor VerticalAnchor { get; init; } = VerticalAnchor.Paragraph;

    /// <summary>How text wraps around this image.</summary>
    public WrapType WrapType { get; init; } = WrapType.None;

    /// <summary>Which side(s) the wrapped text may flow on (wp @wrapText).</summary>
    public WrapTextSide WrapTextSide { get; init; } = WrapTextSide.BothSides;

    /// <summary>Wrap clearance (wp:wrapSquare @distL etc.) between the image edge and wrapped
    /// text, in points. Zero when the document doesn't specify one.</summary>
    public double WrapDistanceLeftPoints { get; init; }

    public double WrapDistanceTopPoints { get; init; }

    public double WrapDistanceRightPoints { get; init; }

    public double WrapDistanceBottomPoints { get; init; }

    /// <summary>Whether this image is behind text (vs in front).</summary>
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

    /// <summary>Rotation in degrees (clockwise). 0 means no rotation.</summary>
    public double RotationDegrees { get; init; }

    /// <summary>Horizontal mirror (a:xfrm/@flipH).</summary>
    public bool FlipHorizontal { get; init; }

    /// <summary>Vertical mirror (a:xfrm/@flipV).</summary>
    public bool FlipVertical { get; init; }

    /// <summary>Source-rectangle crop (a:srcRect). Null = no crop.</summary>
    public ImageCrop? Crop { get; init; }

    /// <summary>The picture's <c>pic:spPr</c> declares an ellipse geometry — Word's circular
    /// "picture style" crop (brochures/03's round photos). The backends clip the draw to the
    /// bounding box's inscribed ellipse.</summary>
    public bool ClipToEllipse { get; init; }

    /// <summary>The picture's <c>pic:spPr</c> custom-geometry crop, as unit-square contours
    /// (same representation as <see cref="FloatingShapeElement.Subpaths"/>), which leave out what they
    /// cover an even number of times.</summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? ClipSubpaths { get; init; }

    /// <summary>
    /// What <see cref="ClipSubpaths"/> are made of, where the outline is more than one plain path: the picture is
    /// drawn in each that is filled, as much lighter or darker as that says, and its line goes round each that is
    /// stroked. Null when the contours say it all.
    /// </summary>
    public IReadOnlyList<ShapeLayer>? ClipLayers { get; init; }

    /// <summary>What the blip does to the picture's colours; see <see cref="ImageElement.Recolor"/>.</summary>
    public ImageRecolor? Recolor { get; init; }

    /// <summary>Constant transparency; see <see cref="ImageElement.Opacity"/>.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>The picture's <c>a:ln</c> outline, null when it has none (<see cref="ImageOutline"/>).</summary>
    public ImageOutline? Outline { get; init; }

    /// <summary>The picture's soft edges and blur, null when it is as sharp as it is stored.</summary>
    public ImageSoftening? Softening { get; init; }

    /// <summary>The shadow it casts, null when it casts none.</summary>
    public DrawingShadow? Shadow { get; init; }

    /// <summary>
    /// Width as a fraction (0..1) of <see cref="WidthRelativeFrom"/>, parsed from
    /// <c>wp14:sizeRelH/wp14:pctWidth</c>. Null when no percentage sizing is present.
    /// When set, the renderer overrides <see cref="WidthPoints"/> with the resolved
    /// percentage of the reference area.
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
    /// <c>wp14:pctPosHOffset</c>. When set, overrides <see cref="HorizontalPositionPoints"/>;
    /// the renderer multiplies it by the page, content-area or column width based on
    /// <see cref="HorizontalAnchor"/>.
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
    /// Copy that shows a picture of itself, <paramref name="drawn"/>, which has the crop, the outline it is
    /// cut to, its line and the effects in its pixels, all but its shadow, and stands <paramref name="besides"/>
    /// points out from it at the left and the right and <paramref name="above"/> at the top and the bottom, with as
    /// much less clearance around it. For an output that has no page to place it on.
    /// </summary>
    public FloatingImageElement Drawn(byte[] drawn, double besides, double above) =>
        new()
        {
            AnchorParagraph = AnchorParagraph,
            Source = Source,
            ImageData = drawn,
            ContentType = "image/png",
            Description = Description,
            Shadow = Shadow,
            WidthPoints = WidthPoints + 2 * besides,
            HeightPoints = HeightPoints + 2 * above,
            HorizontalPositionPoints = HorizontalPositionPoints - besides,
            VerticalPositionPoints = VerticalPositionPoints - above,
            HorizontalAnchor = HorizontalAnchor,
            VerticalAnchor = VerticalAnchor,
            WrapType = WrapType,
            WrapTextSide = WrapTextSide,
            WrapDistanceLeftPoints = WrapDistanceLeftPoints - besides,
            WrapDistanceTopPoints = WrapDistanceTopPoints - above,
            WrapDistanceRightPoints = WrapDistanceRightPoints - besides,
            WrapDistanceBottomPoints = WrapDistanceBottomPoints - above,
            BehindText = BehindText,
            RelativeHeight = RelativeHeight,
            LayoutInCell = LayoutInCell,
            CellAnchorParagraphIndex = CellAnchorParagraphIndex,
            RotationDegrees = RotationDegrees,
            FlipHorizontal = FlipHorizontal,
            FlipVertical = FlipVertical,
            WidthPercent = WidthPercent,
            WidthRelativeFrom = WidthRelativeFrom,
            HeightPercent = HeightPercent,
            HeightRelativeFrom = HeightRelativeFrom,
            HorizontalPositionPercent = HorizontalPositionPercent,
            VerticalPositionPercent = VerticalPositionPercent,
            VerticalStrip = VerticalStrip
        };

    /// <summary>
    /// Copy re-anchored at an absolute page position — used by the table renderer to place
    /// a cell-attached float against its cell's resolved rectangle (layoutInCell semantics).
    /// Percent positioning is cleared (the absolute coordinates already resolved it); every
    /// other member is preserved.
    /// </summary>
    public FloatingImageElement WithAbsolutePosition(double x, double y) =>
        new()
        {
            HorizontalAnchor = HorizontalAnchor.Page,
            HorizontalPositionPoints = x,
            VerticalAnchor = VerticalAnchor.Page,
            VerticalPositionPoints = y,
            CellAnchorParagraphIndex = CellAnchorParagraphIndex,
            Source = Source,
            ImageData = ImageData,
            WidthPoints = WidthPoints,
            HeightPoints = HeightPoints,
            ContentType = ContentType,
            Metafile = Metafile,
            Description = Description,
            RasterFallbackData = RasterFallbackData,
            RasterFallbackContentType = RasterFallbackContentType,
            WrapType = WrapType,
            WrapTextSide = WrapTextSide,
            WrapDistanceLeftPoints = WrapDistanceLeftPoints,
            WrapDistanceTopPoints = WrapDistanceTopPoints,
            WrapDistanceRightPoints = WrapDistanceRightPoints,
            WrapDistanceBottomPoints = WrapDistanceBottomPoints,
            BehindText = BehindText,
            RelativeHeight = RelativeHeight,
            LayoutInCell = LayoutInCell,
            RotationDegrees = RotationDegrees,
            FlipHorizontal = FlipHorizontal,
            FlipVertical = FlipVertical,
            Crop = Crop,
            ClipToEllipse = ClipToEllipse,
            ClipSubpaths = ClipSubpaths,
            ClipLayers = ClipLayers,
            Recolor = Recolor,
            Opacity = Opacity,
            Softening = Softening,
            Shadow = Shadow,
            WidthPercent = WidthPercent,
            WidthRelativeFrom = WidthRelativeFrom,
            HeightPercent = HeightPercent,
            HeightRelativeFrom = HeightRelativeFrom,
        };
}
