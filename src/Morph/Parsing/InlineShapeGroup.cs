/// <summary>
/// An inline drawing that contains a group of primitive shapes and pictures instead of a
/// single picture. Word emits these for icon-style decorations — e.g. the down-arrow glyph on
/// heading rows, the colour-arrow accents on cover pages, or an icon graphic sitting on a
/// coloured circle — built up from connector lines, preset geometry (<c>wps:wsp</c>) and
/// pictures (<c>pic:pic</c>) inside a <c>wpg:wgp</c>. A shape or a text box standing alone in a line is a
/// group of one.
/// </summary>
sealed record InlineShapeGroup
{
    /// <summary>Group's child coordinate-space width (matches <c>wpg:grpSpPr/a:xfrm/a:chExt/@cx</c>, EMU).</summary>
    public required double ChildExtentX { get; init; }

    /// <summary>Group's child coordinate-space height (EMU).</summary>
    public required double ChildExtentY { get; init; }

    /// <summary>Rotation applied to the whole group (degrees, clockwise).</summary>
    public double RotationDegrees { get; init; }

    /// <summary>
    /// Where across its placed box, as a fraction of its width, the group turns. Word turns a group
    /// about the centre of its extent, not of the box its effect edges widen: inline_group_rotation's
    /// dessert photo, in a group turned 200° with 7.3pt of effect edge right and below, stands
    /// 5.8pt left and 8.3pt above where turning about the box's centre put it, as the 30° and 90°
    /// groups' photos stand by what their own edges give.
    /// </summary>
    public double PivotX { get; init; } = 0.5;

    /// <summary>Where down its placed box, as a fraction of its height, the group turns (<see cref="PivotX"/>).</summary>
    public double PivotY { get; init; } = 0.5;

    /// <summary>
    /// How far right and down of its frame on the line the group is drawn, in points. Zero in
    /// compatibility modes 14 and 15; in mode 12, and in a document that declares no mode, Word draws
    /// an inline group its left and top effect edges (<c>wp:effectExtent</c>) further in than the
    /// frame the line reserves for it (see <c>DocumentParser.ParseInlineShapeGroupRun</c>).
    /// </summary>
    public double DrawOffsetXPoints { get; init; }

    /// <inheritdoc cref="DrawOffsetXPoints"/>
    public double DrawOffsetYPoints { get; init; }

    /// <summary>Component shapes in document order — the renderer paints them back to front.</summary>
    public required IReadOnlyList<GroupShape> Shapes { get; init; }

    /// <summary>
    /// The members <see cref="Shapes"/> have no room for, in document order. Where there are any, the layout
    /// composes the drawing of them and the shapes in the order Word paints them
    /// (<see cref="PlacedImage.Composed"/>), and <see cref="Box"/> and <see cref="Extent"/> are given.
    /// </summary>
    public IReadOnlyList<InlineMember> Members { get; init; } = [];

    /// <summary>The size of the box the line keeps for the drawing, as the file states it, in points.</summary>
    public (double Width, double Height) Box { get; init; }

    /// <summary>The drawing's extent in that box, within the edges its effects widen it by.</summary>
    public (double Left, double Top, double Width, double Height) Extent { get; init; }

    /// <summary>Whether the drawing is one shape alone, whose size is its own, and not a <c>wpg:wgp</c>.</summary>
    public bool IsLone { get; init; }

    /// <summary>Whether a picture fills one of the shapes.</summary>
    public bool HoldsPicture =>
        Shapes.Any(_ => _.ImageData != null) ||
        Members.Any(_ => _.Element is FloatingImageElement or FloatingShapeElement {ImageData: not null});

    /// <summary>The text boxes among the <see cref="Members"/>.</summary>
    public IEnumerable<FloatingTextBoxElement> TextBoxes =>
        Members.Select(_ => _.Element).OfType<FloatingTextBoxElement>();

    /// <summary>This drawing with each of its text boxes put through <paramref name="map"/>.</summary>
    public InlineShapeGroup WithTextBoxes(Func<FloatingTextBoxElement, FloatingTextBoxElement> map) =>
        this with
        {
            Members =
            [
                .. Members.Select(member => member.Element is FloatingTextBoxElement textBox
                    ? member with
                    {
                        Element = map(textBox)
                    }
                    : member)
            ]
        };
}

/// <summary>
/// A primitive shape or picture inside an <see cref="InlineShapeGroup"/>. Coordinates and
/// dimensions are in the group's child coordinate space (EMU); the renderer scales them into
/// the inline fragment's pixel rectangle.
/// </summary>
sealed class GroupShape
{
    /// <summary>Top-left X in child coordinate space.</summary>
    public required double X { get; init; }

    /// <summary>Top-left Y in child coordinate space.</summary>
    public required double Y { get; init; }

    /// <summary>Width in child coordinate space (zero for vertical lines).</summary>
    public required double Width { get; init; }

    /// <summary>Height in child coordinate space (zero for horizontal lines).</summary>
    public required double Height { get; init; }

    /// <summary>Stroke colour as 6-digit hex (e.g. "4A7F74"). Defaults to black.</summary>
    public string ColorHex { get; init; } = "000000";

    /// <summary>Line/stroke width in EMU. Converted to points by the renderer.</summary>
    public double LineWidthEmu { get; init; }

    /// <summary>Stroke opacity, 0.0 (fully transparent) to 1.0 (fully opaque). Defaults to 1.0.</summary>
    public double LineAlpha { get; init; } = 1.0;

    /// <summary>
    /// The stroke's dash as alternating on/off lengths in multiples of the line width
    /// (<c>a:ln/a:prstDash</c>, see <see cref="FloatingShapeElement.LineDashPattern"/>), or null for a
    /// solid stroke.
    /// </summary>
    public IReadOnlyList<double>? LineDashPattern { get; init; }

    /// <summary>True when the shape is flipped vertically (a:xfrm/@flipV="1").</summary>
    public bool FlipVertical { get; init; }

    /// <summary>True when the shape is flipped horizontally (a:xfrm/@flipH="1").</summary>
    public bool FlipHorizontal { get; init; }

    /// <summary>Geometry preset — currently <c>line</c>, <c>rect</c> or <c>ellipse</c>.</summary>
    public GroupShapeGeometry Geometry { get; init; } = GroupShapeGeometry.Line;

    /// <summary>
    /// Outline contours for geometry richer than <see cref="Geometry"/> can express — an
    /// <c>a:custGeom</c> or a built preset (hexagon, roundRect, plaque, …) — as closed polylines
    /// normalized to the unit square of this shape's box, exactly like
    /// <see cref="FloatingShapeElement.Subpaths"/>. When set, renderers draw these (scaled into
    /// the box, honouring the flip flags) instead of the <see cref="Geometry"/> primitive.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Subpaths { get; init; }

    /// <summary>
    /// True when <see cref="Subpaths"/> came from an <c>a:custGeom</c> with no <c>a:close</c>: the
    /// outline is an open polyline, stroked without the closing segment (brochures/04's roof
    /// chevrons are a three-point <c>moveTo</c>/<c>lnTo</c>/<c>lnTo</c> stroke). A fill still closes it.
    /// </summary>
    public bool OpenOutline { get; init; }

    /// <summary>True when the outline declares round end caps (<c>a:ln/@cap="rnd"</c>).</summary>
    public bool RoundCap { get; init; }

    /// <summary>
    /// True when the outline declares square end caps (<c>a:ln/@cap="sq"</c>), which run a line half a
    /// stroke past each end: the connector lines of Word's arrow icons declare them and meet in a
    /// clean corner. A line that declares no cap ends flat, as Word draws it: newsletters/07's 5pt
    /// rule is a stroke from 41.4 to 131.6pt in Word's XPS with no cap, 90.2pt as its extent.
    /// </summary>
    public bool SquareCap { get; init; }

    /// <summary>How the outline goes round its corners.</summary>
    public StrokeJoin LineJoin { get; init; }

    /// <summary>The <see cref="LineJoin"/> as SVG says it, or nothing for an outline with no corner to say it of.</summary>
    public string SvgLineJoin =>
        Subpaths != null
            ? LineJoin.SvgAttributes
            : Geometry == GroupShapeGeometry.Rectangle
                ? LineJoin.SvgBoxAttributes
                : "";

    /// <summary>Solid fill colour (rectangles and ellipses only). Null = no fill / stroke-only line.</summary>
    public string? FillColorHex { get; init; }

    /// <summary>Fill opacity, 0.0 (fully transparent) to 1.0 (fully opaque). Defaults to 1.0.</summary>
    public double FillAlpha { get; init; } = 1.0;

    /// <summary>
    /// Image filling the shape, clipped to <see cref="Geometry"/> and taking precedence over
    /// <see cref="FillColorHex"/>. Set for the group's <c>pic:pic</c> members: an icon graphic on
    /// a <c>rect</c>, or a photo circle-cropped by an <c>ellipse</c>. Null for plain shapes.
    /// </summary>
    public byte[]? ImageData { get; init; }

    /// <summary>MIME type of <see cref="ImageData"/>, e.g. <c>image/svg+xml</c> or <c>image/png</c>.</summary>
    public string? ImageContentType { get; init; }

    /// <summary>
    /// Raster blob the ImageSharp and PDF painters draw when an SVG <see cref="ImageData"/> is one
    /// the SVG reader gives up (<see cref="SvgDrawing.For"/>). Skia hands a group's SVG to Svg.Skia
    /// whatever is in it, and does not use this.
    /// </summary>
    public byte[]? ImageRasterFallbackData { get; init; }

    /// <summary>Source-rectangle crop (<c>a:srcRect</c>) applied to <see cref="ImageData"/>. Null when uncropped.</summary>
    public ImageCrop? ImageCrop { get; init; }

    /// <summary>The colour effects of the blip of <see cref="ImageData"/>. Null when it has none.</summary>
    public ImageRecolor? ImageRecolor { get; init; }

    /// <summary>The constant transparency of that blip (<c>a:alphaModFix</c>), 1 when it has none.</summary>
    public double ImageOpacity { get; init; } = 1;

    /// <summary>Alt text for <see cref="ImageData"/> (the picture's <c>descr</c>/<c>title</c>). Used by the exporters.</summary>
    public string? ImageDescription { get; init; }

    /// <summary>Drop shadow cast behind the shape (<c>a:effectLst/a:outerShdw</c>). Null when there is none.</summary>
    public GroupShadow? Shadow { get; init; }
}

/// <summary>
/// An <c>a:outerShdw</c> drop shadow on a group member — the offset copy of its geometry that
/// Word paints behind it, e.g. under the circle-cropped photos on menu templates.
/// </summary>
sealed class GroupShadow
{
    /// <summary>Horizontal offset in the group's child coordinate space (EMU); positive is right.</summary>
    public required double OffsetX { get; init; }

    /// <summary>Vertical offset in the group's child coordinate space (EMU); positive is down.</summary>
    public required double OffsetY { get; init; }

    /// <summary>Shadow colour as 6-digit hex (e.g. "000000").</summary>
    public string ColorHex { get; init; } = "000000";

    /// <summary>Shadow opacity, 0.0 (invisible) to 1.0 (opaque).</summary>
    public double Alpha { get; init; } = 1.0;
}

enum GroupShapeGeometry
{
    Line,
    Rectangle,
    Ellipse
}
