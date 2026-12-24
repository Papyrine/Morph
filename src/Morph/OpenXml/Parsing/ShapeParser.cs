using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

static class ShapeParser
{
    /// <summary>
    /// Parses a Drawing element to extract background shapes (solid fill or image fill shapes behind text).
    /// Filters out decorative shapes (those with complex bezier paths) and returns remaining shapes.
    /// </summary>
    public static List<FloatingShapeElement> ParseBackgroundShapes(Drawing drawing, ThemeColors? themeColors, MainDocumentPart? mainPart = null, Func<OpenXmlPart, byte[]>? partBytes = null, Dictionary<DocumentElement, OpenXmlElement>? childSources = null, PageSettings? alignmentPage = null)
    {
        var result = new List<FloatingShapeElement>();

        // Must be an anchored drawing with behindDoc attribute
        var anchor = drawing.GetFirstChild<DW.Anchor>();
        if (anchor == null || anchor.BehindDoc?.Value != true)
        {
            return result;
        }

        var extent = anchor.Extent;
        if (extent == null)
        {
            return result;
        }

        var anchorDimensions = extent.GetDimensions();
        if (anchorDimensions == null)
        {
            return result;
        }

        var (anchorWidthPt, anchorHeightPt) = anchorDimensions.Value;

        // Parse base positioning from anchor. The alignment page metrics MUST match what the
        // walk passes for the same drawing — the dual-parse dedup compares folded positions.
        var positioning = anchor.ParsePositioning(page: alignmentPage);

        var wgp = drawing.Descendants<WPG.WordprocessingGroup>().FirstOrDefault();
        if (wgp != null)
        {
            var grpSpPr = wgp.GetFirstChild<WPG.GroupShapeProperties>();
            var grpXfrm = grpSpPr?.GetFirstChild<A.TransformGroup>();

            // Child coordinate space (source)
            long chOffX = 0, chOffY = 0;
            long chExtCx = 1, chExtCy = 1;

            var chOff = grpXfrm?.ChildOffset;
            var chExt = grpXfrm?.ChildExtents;

            if (chOff != null)
            {
                chOffX = chOff.X ?? 0;
                chOffY = chOff.Y ?? 0;
            }

            if (chExt != null)
            {
                chExtCx = chExt.Cx ?? 1;
                chExtCy = chExt.Cy ?? 1;
            }

            // Calculate scale factors (anchor extent / child extent). Degenerate lengths
            // clamp to 1 — a zero-width connector-only group is 0/0 and NaN'd every child
            // position (cards/06's page-2 fold lines; see the walk's identical guard).
            double rootExtCx = extent.Cx ?? 1;
            double rootExtCy = extent.Cy ?? 1;
            var scaleX = Math.Max(rootExtCx, 1) / Math.Max(chExtCx, 1);
            var scaleY = Math.Max(rootExtCy, 1) / Math.Max(chExtCy, 1);

            // The group's frame in anchor-relative points — children clip to it (Word cuts a
            // group's children at the group's extent box). A zero-area frame must not clip.
            (double Left, double Top, double Width, double Height)? groupFrame =
                extent.Cx != null &&
                extent.Cy != null &&
                extent.Cx.Value > 0 &&
                extent.Cy.Value > 0
                    ? (positioning.HorizontalPositionPoints,
                        positioning.VerticalPositionPoints,
                        extent.Cx.Value.EmuToPoints(),
                        extent.Cy.Value.EmuToPoints())
                    : null;

            // Process ALL non-decorative shapes in the group
            foreach (var wsp in wgp.Descendants<WPS.WordprocessingShape>())
            {
                var shapeElement = ParseGroupedShape(wsp, themeColors, positioning,
                    chOffX, chOffY, scaleX, scaleY, mainPart, partBytes, groupFrame);
                if (shapeElement != null)
                {
                    result.Add(shapeElement);
                    childSources?[shapeElement] = wsp;
                }
            }
        }
        else
        {
            // Standalone shape
            var wsp = drawing.Descendants<WPS.WordprocessingShape>().FirstOrDefault();
            if (wsp != null)
            {
                var shapeElement = ParseStandaloneShape(wsp, themeColors, positioning,
                    anchorWidthPt, anchorHeightPt, mainPart, partBytes);
                if (shapeElement != null)
                {
                    result.Add(shapeElement);
                }
            }
        }

        return result;
    }

    static FloatingShapeElement? ParseStandaloneShape(
        WPS.WordprocessingShape wsp,
        ThemeColors? themeColors,
        AnchorPositioning positioning,
        double widthPoints,
        double heightPoints,
        MainDocumentPart? mainPart,
        Func<OpenXmlPart, byte[]>? partBytes)
    {
        var shapeProps = wsp.GetFirstChild<WPS.ShapeProperties>();
        if (shapeProps == null)
        {
            return null;
        }

        var (lineColor, lineWidth, lineAlpha) = ExtractLineStyle(wsp, shapeProps, themeColors);
        var preset = ExtractPresetShape(shapeProps);
        var subpaths = ExtractSubpaths(shapeProps)
                       ?? PresetShapeGeometry.TryBuild(shapeProps.GetFirstChild<A.PresetGeometry>(), widthPoints, heightPoints);
        var layers = Layers(shapeProps, widthPoints, heightPoints);
        var (rotation, flipH, flipV) = ExtractTransform(shapeProps.GetFirstChild<A.Transform2D>());

        var solidFill = shapeProps.GetFirstChild<A.SolidFill>();
        if (solidFill != null)
        {
            var fillColorHex = ExtractSolidFillColor(solidFill, themeColors);
            if (fillColorHex != null)
            {
                return new()
                {
                    WidthPoints = widthPoints,
                    HeightPoints = heightPoints,
                    RelativeHeight = positioning.RelativeHeight,
                    LayoutInCell = positioning.LayoutInCell,
                    HorizontalPositionPoints = positioning.HorizontalPositionPoints,
                    VerticalPositionPoints = positioning.VerticalPositionPoints,
                    HorizontalAnchor = positioning.HorizontalAnchor,
                    VerticalAnchor = positioning.VerticalAnchor,
                    BehindText = true,
                    WidthPercent = positioning.WidthPercent,
                    WidthRelativeFrom = positioning.WidthRelativeFrom,
                    HeightPercent = positioning.HeightPercent,
                    HeightRelativeFrom = positioning.HeightRelativeFrom,
                    HorizontalPositionPercent = positioning.HorizontalPositionPercent,
                    VerticalPositionPercent = positioning.VerticalPositionPercent,
                    VerticalStrip = positioning.VerticalStrip,
                    FillColorHex = fillColorHex,
                    FillAlpha = ExtractSolidFillAlpha(solidFill),
                    LineColorHex = lineColor,
                    LineWidthPoints = lineWidth,
                    LineAlpha = lineAlpha,
                    Preset = preset,
                    Subpaths = subpaths,
                    Layers = layers,
                    RotationDegrees = rotation,
                    FlipHorizontal = flipH,
                    FlipVertical = flipV
                };
            }
        }

        // Try gradient and pattern fills
        if (shapeProps.GetFirstChild<A.GradientFill>() != null ||
            shapeProps.GetFirstChild<A.PatternFill>() != null)
        {
            var (gradient, pattern, fillColorHex) = ExtractPaintedFill(shapeProps, themeColors);
            if (fillColorHex != null)
            {
                return new()
                {
                    WidthPoints = widthPoints,
                    HeightPoints = heightPoints,
                    RelativeHeight = positioning.RelativeHeight,
                    LayoutInCell = positioning.LayoutInCell,
                    HorizontalPositionPoints = positioning.HorizontalPositionPoints,
                    VerticalPositionPoints = positioning.VerticalPositionPoints,
                    HorizontalAnchor = positioning.HorizontalAnchor,
                    VerticalAnchor = positioning.VerticalAnchor,
                    BehindText = true,
                    WidthPercent = positioning.WidthPercent,
                    WidthRelativeFrom = positioning.WidthRelativeFrom,
                    HeightPercent = positioning.HeightPercent,
                    HeightRelativeFrom = positioning.HeightRelativeFrom,
                    HorizontalPositionPercent = positioning.HorizontalPositionPercent,
                    VerticalPositionPercent = positioning.VerticalPositionPercent,
                    VerticalStrip = positioning.VerticalStrip,
                    Gradient = gradient,
                    Pattern = pattern,
                    FillColorHex = fillColorHex,
                    LineColorHex = lineColor,
                    LineWidthPoints = lineWidth,
                    LineAlpha = lineAlpha,
                    Preset = preset,
                    Subpaths = subpaths,
                    Layers = layers,
                    RotationDegrees = rotation,
                    FlipHorizontal = flipH,
                    FlipVertical = flipV
                };
            }
        }

        // Try blip fill (image fill)
        var blipFill = shapeProps.GetFirstChild<A.BlipFill>();
        if (blipFill != null &&
            mainPart != null)
        {
            var (imageData, contentType) = ExtractBlipFillImage(blipFill, mainPart, partBytes);
            if (imageData != null)
            {
                return new()
                {
                    WidthPoints = widthPoints,
                    HeightPoints = heightPoints,
                    RelativeHeight = positioning.RelativeHeight,
                    LayoutInCell = positioning.LayoutInCell,
                    HorizontalPositionPoints = positioning.HorizontalPositionPoints,
                    VerticalPositionPoints = positioning.VerticalPositionPoints,
                    HorizontalAnchor = positioning.HorizontalAnchor,
                    VerticalAnchor = positioning.VerticalAnchor,
                    BehindText = true,
                    WidthPercent = positioning.WidthPercent,
                    WidthRelativeFrom = positioning.WidthRelativeFrom,
                    HeightPercent = positioning.HeightPercent,
                    HeightRelativeFrom = positioning.HeightRelativeFrom,
                    HorizontalPositionPercent = positioning.HorizontalPositionPercent,
                    VerticalPositionPercent = positioning.VerticalPositionPercent,
                    VerticalStrip = positioning.VerticalStrip,
                    ImageData = imageData,
                    ImageContentType = contentType,
                    ImageOpacity = BlipReader.ReadBlipOpacity(blipFill.GetFirstChild<A.Blip>()),
                    ImageCrop = BlipReader.ReadCrop(blipFill),
                    ImageTile = BlipReader.ReadTile(blipFill, imageData),
                    LineColorHex = lineColor,
                    LineWidthPoints = lineWidth,
                    LineAlpha = lineAlpha,
                    Preset = preset,
                    Subpaths = subpaths,
                    Layers = layers,
                    RotationDegrees = rotation,
                    FlipHorizontal = flipH,
                    FlipVertical = flipV
                };
            }
        }

        // A shape can take its fill from the style's a:fillRef rather than spPr, as a template's
        // accent bands do: business-plans/13's cover band is a rect with <a:ln><a:noFill/> whose
        // colour lives only in <wps:style><a:fillRef><a:schemeClr>, and has no line to draw either.
        var refFill = ResolveFillReferenceColor(wsp, themeColors);
        if (refFill != null)
        {
            return new()
            {
                WidthPoints = widthPoints,
                HeightPoints = heightPoints,
                RelativeHeight = positioning.RelativeHeight,
                LayoutInCell = positioning.LayoutInCell,
                HorizontalPositionPoints = positioning.HorizontalPositionPoints,
                VerticalPositionPoints = positioning.VerticalPositionPoints,
                HorizontalAnchor = positioning.HorizontalAnchor,
                VerticalAnchor = positioning.VerticalAnchor,
                BehindText = true,
                WidthPercent = positioning.WidthPercent,
                WidthRelativeFrom = positioning.WidthRelativeFrom,
                HeightPercent = positioning.HeightPercent,
                HeightRelativeFrom = positioning.HeightRelativeFrom,
                HorizontalPositionPercent = positioning.HorizontalPositionPercent,
                VerticalPositionPercent = positioning.VerticalPositionPercent,
                VerticalStrip = positioning.VerticalStrip,
                FillColorHex = refFill,
                LineColorHex = lineColor,
                LineWidthPoints = lineWidth,
                LineAlpha = lineAlpha,
                Preset = preset,
                Subpaths = subpaths,
                Layers = layers,
                RotationDegrees = rotation,
                FlipHorizontal = flipH,
                FlipVertical = flipV
            };
        }

        return TryBuildOutlineOnlyShape(wsp, shapeProps, positioning, widthPoints, heightPoints,
            0, 0, lineColor, lineWidth, lineAlpha, preset, subpaths, layers, rotation, flipH, flipV);
    }

    /// <summary>
    /// Resolves the colour a shape's <c>wps:style/a:fillRef</c> names, or null when it has none.
    /// Same shape as the <c>lnRef</c> resolution in <see cref="ExtractLineStyle"/>.
    /// </summary>
    static string? ResolveFillReferenceColor(WPS.WordprocessingShape wsp, ThemeColors? themeColors)
    {
        var fillRef = wsp.GetFirstChild<WPS.ShapeStyle>()?.FillReference;
        if (fillRef == null)
        {
            return null;
        }

        var scheme = fillRef.GetFirstChild<A.SchemeColor>();
        if (scheme?.Val?.HasValue == true &&
            themeColors != null)
        {
            var value = ((IEnumValue) scheme.Val.Value).Value;
            return themeColors.ResolveColor(value, ExtractColorTransforms(scheme));
        }

        var rgb = fillRef.GetFirstChild<A.RgbColorModelHex>();
        if (rgb?.Val?.HasValue == true)
        {
            return ApplyLiteralColorTransforms(rgb.Val.Value!, rgb);
        }

        return null;
    }

    /// <summary>
    /// Outline-only shape (<c>a:noFill</c> + a visible <c>a:ln</c>): Word draws the frame
    /// (business/06's LOGO box, labels/02's label borders, letters/05's teal triangle).
    /// Guarded: a wsp that carries a text box strokes its chrome on the text-box path
    /// (labels/04's outline shapes double-drew), and a CUSTOM geometry that produced no
    /// contours (arc-path doodles) would stroke a bounding box Word doesn't draw.
    /// </summary>
    static FloatingShapeElement? TryBuildOutlineOnlyShape(
        WPS.WordprocessingShape wsp,
        WPS.ShapeProperties shapeProps,
        AnchorPositioning positioning,
        double widthPoints,
        double heightPoints,
        double offsetX,
        double offsetY,
        string? lineColor,
        double? lineWidth,
        double lineAlpha,
        PresetShape preset,
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths,
        IReadOnlyList<ShapeLayer>? layers,
        double rotation,
        bool flipH,
        bool flipV)
    {
        if (lineColor == null || lineWidth is not > 0)
        {
            return null;
        }

        if (wsp.GetFirstChild<WPS.TextBoxInfo2>() != null)
        {
            return null;
        }

        if (subpaths == null &&
            !HasStrokeablePresetOutline(shapeProps))
        {
            return null;
        }

        return new()
        {
            WidthPoints = widthPoints,
            HeightPoints = heightPoints,
            RelativeHeight = positioning.RelativeHeight,
            LayoutInCell = positioning.LayoutInCell,
            HorizontalPositionPoints = positioning.HorizontalPositionPoints + offsetX,
            VerticalPositionPoints = positioning.VerticalPositionPoints + offsetY,
            HorizontalAnchor = positioning.HorizontalAnchor,
            VerticalAnchor = positioning.VerticalAnchor,
            BehindText = true,
            LineColorHex = lineColor,
            LineWidthPoints = lineWidth,
            LineAlpha = lineAlpha,
            Preset = preset,
            Subpaths = subpaths,
            Layers = layers,
            RotationDegrees = rotation,
            FlipHorizontal = flipH,
            FlipVertical = flipV
        };
    }

    /// <summary>
    /// Extracts the shape outline (color + width in points) from a wsp's <c>spPr/a:ln</c> and
    /// <c>wps:style/a:lnRef</c>. DrawingML layers the direct <c>a:ln</c> over the theme line style
    /// that <c>a:lnRef/@idx</c> names, so colour and width fall back independently: an <c>a:ln</c>
    /// naming only a colour still strokes, at the theme's width, and one naming only a width
    /// strokes in the lnRef's colour. Returns (null, null) when the shape has no stroke — an
    /// <c>a:noFill</c> line, or nothing left to fall back on.
    /// </summary>
    public static (string? color, double? widthPoints, double alpha) ExtractLineStyle(WPS.WordprocessingShape wsp, WPS.ShapeProperties shapeProps, ThemeColors? themeColors)
    {
        var directLn = shapeProps.GetFirstChild<A.Outline>();

        // Explicit no-fill on the line means no stroke, whatever the style reference says.
        if (directLn?.GetFirstChild<A.NoFill>() != null)
        {
            return (null, null, 1);
        }

        var (refColor, refWidthPoints) = ExtractLineReferenceStyle(wsp, themeColors);

        var directSolid = directLn?.GetFirstChild<A.SolidFill>();
        var color = directSolid != null
            ? ExtractSolidFillColor(directSolid, themeColors)
            : refColor;

        var widthPoints = directLn?.Width?.Value is { } emu
            ? ((long) emu).EmuToPoints()
            : refWidthPoints;

        // Word's decorative frames rely on line opacity: menus/09's 6.75pt octagon border is a
        // light grey at 16% alpha over a dark card — opaque it reads as a fat silver band.
        var alpha = directSolid != null ? ExtractSolidFillAlpha(directSolid) : 1;

        return (color, widthPoints, alpha);
    }

    /// <summary>
    /// The glyph colour a <c>wps:style/a:fontRef</c> declares. DrawingML's text-style reference is
    /// the fallback BELOW the w:rPr/style chain: Word colours a text box's glyphs from it only when
    /// neither the run nor its styles name a colour (wedding/08's circled ampersand is white purely
    /// through a <c>schemeClr lt1</c> fontRef, while menus/03's labels take their style's white over
    /// a <c>dk1</c> fontRef). Returns null when the shape declares no fontRef colour.
    /// </summary>
    public static string? ExtractFontReferenceColor(WPS.WordprocessingShape wsp, ThemeColors? themeColors) =>
        ExtractFontReferenceColor(wsp.GetFirstChild<WPS.ShapeStyle>()?.FontReference, themeColors);

    /// <summary>The colour an <c>a:fontRef</c> names, whichever kind of shape style holds it; null when there is none.</summary>
    public static string? ExtractFontReferenceColor(A.FontReference? fontReference, ThemeColors? themeColors)
    {
        if (fontReference == null)
        {
            return null;
        }

        var scheme = fontReference.GetFirstChild<A.SchemeColor>();
        if (scheme?.Val?.HasValue == true &&
            themeColors != null)
        {
            var schemeValue = ((IEnumValue) scheme.Val.Value).Value;
            return themeColors.ResolveColor(schemeValue, ExtractColorTransforms(scheme));
        }

        var rgb = fontReference.GetFirstChild<A.RgbColorModelHex>();
        if (rgb?.Val?.HasValue == true)
        {
            return ApplyLiteralColorTransforms(rgb.Val.Value!, rgb);
        }

        return null;
    }

    /// <summary>
    /// The theme line style a <c>wps:style/a:lnRef</c> selects: the width comes from the theme's
    /// <c>lnStyleLst</c> (1-based by <c>@idx</c>), the colour from the lnRef's own colour child,
    /// which overrides the theme line's <c>phClr</c> placeholder.
    /// </summary>
    static (string? color, double? widthPoints) ExtractLineReferenceStyle(WPS.WordprocessingShape wsp, ThemeColors? themeColors)
    {
        var lnRef = wsp.GetFirstChild<WPS.ShapeStyle>()?.LineReference;
        if (lnRef?.Index?.Value is not { } refIdx || refIdx == 0)
        {
            return (null, null);
        }

        var widths = (themeColors ?? new()).LineStyleWidthsEmu;
        var refEmu = refIdx < widths.Count ? widths[(int) refIdx] : 0;
        if (refEmu <= 0)
        {
            return (null, null);
        }

        string? refColor = null;
        var refScheme = lnRef.GetFirstChild<A.SchemeColor>();
        if (refScheme?.Val?.HasValue == true &&
            themeColors != null)
        {
            var schemeValue = ((IEnumValue) refScheme.Val.Value).Value;
            var transforms = ExtractColorTransforms(refScheme);
            refColor = themeColors.ResolveColor(schemeValue, transforms);
        }
        else
        {
            var refRgb = lnRef.GetFirstChild<A.RgbColorModelHex>();
            if (refRgb?.Val?.HasValue == true)
            {
                refColor = ApplyLiteralColorTransforms(refRgb.Val.Value!, refRgb);
            }
        }

        return (refColor, refEmu.EmuToPoints());
    }

    /// <summary>Maps <c>a:prstGeom/@prst</c> values to our <see cref="PresetShape"/> enum.</summary>
    public static PresetShape ExtractPresetShape(WPS.ShapeProperties shapeProps)
    {
        var prstGeom = shapeProps.GetFirstChild<A.PresetGeometry>();
        if (prstGeom?.Preset?.Value == A.ShapeTypeValues.Ellipse)
        {
            return PresetShape.Ellipse;
        }

        return PresetShape.Rect;
    }

    /// <summary>True when the shape is a <c>prstGeom prst="line"</c> connector — these are
    /// stroke-only with no fill and typically have a zero <c>cx</c> or <c>cy</c>.</summary>
    public static bool IsLineShape(WPS.ShapeProperties? shapeProps)
    {
        var prstGeom = shapeProps?.GetFirstChild<A.PresetGeometry>();
        var preset = prstGeom?.Preset?.Value;

        // straightConnector1 is Word's "Straight Arrow Connector" and draws exactly like a line —
        // wedding/04's green section rules are zero-height (cy=0) straightConnector1 shapes, and
        // matching only prst="line" left every one of them undrawn.
        return preset == A.ShapeTypeValues.Line ||
               preset == A.ShapeTypeValues.StraightConnector1;
    }

    /// <summary>
    /// Whether an outline-only shape WITHOUT parsed contours can stroke its geometry
    /// faithfully: a plain rect/ellipse preset strokes as itself, but a custGeom or a
    /// preset outside <see cref="PresetShapeGeometry"/>'s coverage (triangle etc.) would
    /// stroke its bounding box — a frame Word doesn't draw.
    /// </summary>
    public static bool HasStrokeablePresetOutline(OpenXmlElement shapeProps)
    {
        if (shapeProps.GetFirstChild<A.CustomGeometry>() != null)
        {
            return false;
        }

        var prst = shapeProps.GetFirstChild<A.PresetGeometry>()?.Preset?.Value;
        return prst == null || prst == A.ShapeTypeValues.Rectangle || prst == A.ShapeTypeValues.Ellipse;
    }

    /// <summary>
    /// The outline a text box's shape draws, in the unit square, when it is richer than its
    /// rectangle: a custom geometry, a built preset, or an ellipse, which
    /// <see cref="PresetShapeGeometry"/> leaves to the painters' own ellipse for plain shapes but a
    /// text box has no such path (modern-basic-black-yellow-standard's round "LOGO").
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? TextBoxOutline(OpenXmlElement? properties, double widthPoints, double heightPoints)
    {
        if (properties == null)
        {
            return null;
        }

        var preset = properties.GetFirstChild<A.PresetGeometry>();
        if (preset?.Preset?.Value == A.ShapeTypeValues.Ellipse)
        {
            const int points = 128;
            return
            [
                [
                    .. Enumerable.Range(0, points)
                        .Select(_ => (0.5 + 0.5 * Math.Cos(2 * Math.PI * _ / points), 0.5 + 0.5 * Math.Sin(2 * Math.PI * _ / points)))
                ]
            ];
        }

        return ExtractSubpaths(properties) ??
               PresetShapeGeometry.TryBuild(preset, widthPoints, heightPoints);
    }

    /// <summary>
    /// What a shape of these properties is painted in, when its preset is more than one outline
    /// (<see cref="PresetShapeGeometry.TryBuildLayers"/>); null when it has a geometry of its own.
    /// </summary>
    public static IReadOnlyList<ShapeLayer>? Layers(OpenXmlElement? properties, double width, double height)
    {
        if (properties == null ||
            properties.GetFirstChild<A.CustomGeometry>() != null)
        {
            return null;
        }

        return PresetShapeGeometry.TryBuildLayers(properties.GetFirstChild<A.PresetGeometry>(), width, height);
    }

    /// <summary>Where a text body stands its text up and down its box (<c>a:bodyPr/@anchor</c>, top by default).</summary>
    public static CellVerticalAlignment TextAnchor(A.TextAnchoringTypeValues? anchor)
    {
        if (anchor == A.TextAnchoringTypeValues.Center)
        {
            return CellVerticalAlignment.Center;
        }

        if (anchor == A.TextAnchoringTypeValues.Bottom)
        {
            return CellVerticalAlignment.Bottom;
        }

        return CellVerticalAlignment.Top;
    }

    /// <summary>
    /// Extracts the closed contours of an <c>a:custGeom</c> as a list of sub-paths — each a
    /// polyline of points normalized into the unit square (0..1) of its path's declared
    /// <c>w</c>/<c>h</c>. Every <c>a:moveTo</c> begins a new contour, so disjoint pieces and
    /// holes stay separate rather than being joined by connector lines. Cubic and quadratic
    /// beziers are flattened into <see cref="bezierFlattenSegments"/> line segments. Returns
    /// null when the geometry is missing, uses ArcTo (whose parameters the de Casteljau
    /// flattening can't consume), or yields no contour with at least
    /// <paramref name="minContourPoints"/> points — those cases fall back to the bounding rect.
    /// <paramref name="minContourPoints"/> defaults to 3 (a fillable polygon); pass 2 to keep an
    /// open two-point line segment (<c>moveTo</c> + <c>lnTo</c>) that will be stroked rather than
    /// filled — e.g. the thin accent rules in the Agenda template.
    /// <para>
    /// <paramref name="sizePoints"/> is the box the contours will be drawn at, when the caller knows
    /// it. A curve is then cut into segments no longer than <see cref="flattenStepPoints"/>, rather
    /// than the fixed <see cref="bezierFlattenSegments"/>: twelve chords to a quarter circle are
    /// invisible on an icon and plain facets on a slide-sized one — Basic.pptx's title arch (a 360pt
    /// radius) and its closing circle drew as polygons. Without a size the fixed count stands.
    /// </para>
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? ExtractSubpaths(OpenXmlElement shapeProps, int minContourPoints = 3, (double Width, double Height)? sizePoints = null)
    {
        var custGeom = shapeProps.GetFirstChild<A.CustomGeometry>();
        var pathList = custGeom?.GetFirstChild<A.PathList>();
        if (pathList == null)
        {
            return null;
        }

        if (pathList.Descendants<A.ArcTo>().Any())
        {
            return null;
        }

        var subpaths = new List<IReadOnlyList<(double X, double Y)>>();
        foreach (var path in pathList.Elements<A.Path>())
        {
            AppendPathContours(path, subpaths, minContourPoints, sizePoints);
        }

        if (subpaths.Count > 0)
        {
            return subpaths;
        }

        return null;
    }

    /// <summary>
    /// Walks a single <c>a:path</c>, banking each <c>moveTo</c>…<c>close</c> run whose point
    /// count reaches <paramref name="minContourPoints"/> as its own contour. Points are
    /// normalized into the unit square of the path's <c>w</c>/<c>h</c>.
    /// </summary>
    static void AppendPathContours(A.Path path, List<IReadOnlyList<(double X, double Y)>> subpaths, int minContourPoints, (double Width, double Height)? sizePoints)
    {
        var pathW = path.Width?.Value ?? 0;
        var pathH = path.Height?.Value ?? 0;
        if (pathW <= 0 || pathH <= 0)
        {
            return;
        }

        var currentX = 0d;
        var currentY = 0d;
        List<(double X, double Y)>? contour = null;

        bool TryReadPoint(A.Point? point, out double x, out double y)
        {
            x = 0;
            y = 0;
            if (point?.X is null || point.Y is null)
            {
                return false;
            }

            if (!long.TryParse(point.X.Value, out var px) ||
                !long.TryParse(point.Y.Value, out var py))
            {
                return false;
            }

            x = px / (double) pathW;
            y = py / (double) pathH;
            return true;
        }

        // How many chords a curve through these unit-square points is cut into: the fixed count,
        // or with a known size enough that none is longer than flattenStepPoints. The control
        // polygon is never shorter than the curve, so it bounds the chord length from above.
        int Segments(params ReadOnlySpan<(double X, double Y)> points)
        {
            if (sizePoints is not { } size)
            {
                return bezierFlattenSegments;
            }

            var length = 0d;
            for (var i = 1; i < points.Length; i++)
            {
                var dx = (points[i].X - points[i - 1].X) * size.Width;
                var dy = (points[i].Y - points[i - 1].Y) * size.Height;
                length += Math.Sqrt(dx * dx + dy * dy);
            }

            return Math.Clamp((int) Math.Ceiling(length / flattenStepPoints), bezierFlattenSegments, maxFlattenSegments);
        }

        // Bank the in-progress contour (if it has enough points) and reset.
        void Flush()
        {
            if (contour != null &&
                contour.Count >= minContourPoints)
            {
                subpaths.Add(contour);
            }

            contour = null;
        }

        foreach (var child in path.ChildElements)
        {
            switch (child)
            {
                case A.MoveTo move:
                    Flush();
                    if (TryReadPoint(move.Point, out var mx, out var my))
                    {
                        contour = [(mx, my)];
                        currentX = mx;
                        currentY = my;
                    }

                    break;
                case A.LineTo line:
                    if (contour != null &&
                        TryReadPoint(line.Point, out var lx, out var ly))
                    {
                        contour.Add((lx, ly));
                        currentX = lx;
                        currentY = ly;
                    }

                    break;
                case A.CubicBezierCurveTo cubic:
                {
                    var points = cubic.Elements<A.Point>().ToList();
                    if (contour != null &&
                        points.Count == 3 &&
                        TryReadPoint(points[0], out var c1x, out var c1y) &&
                        TryReadPoint(points[1], out var c2x, out var c2y) &&
                        TryReadPoint(points[2], out var ex, out var ey))
                    {
                        var segments = Segments((currentX, currentY), (c1x, c1y), (c2x, c2y), (ex, ey));
                        for (var i = 1; i <= segments; i++)
                        {
                            var t = i / (double) segments;
                            var omt = 1 - t;
                            var x = omt * omt * omt * currentX +
                                    3 * omt * omt * t * c1x +
                                    3 * omt * t * t * c2x +
                                    t * t * t * ex;
                            var y = omt * omt * omt * currentY +
                                    3 * omt * omt * t * c1y +
                                    3 * omt * t * t * c2y +
                                    t * t * t * ey;
                            contour.Add((x, y));
                        }

                        currentX = ex;
                        currentY = ey;
                    }

                    break;
                }
                case A.QuadraticBezierCurveTo quad:
                {
                    var points = quad.Elements<A.Point>().ToList();
                    if (contour != null &&
                        points.Count == 2 &&
                        TryReadPoint(points[0], out var c1x, out var c1y) &&
                        TryReadPoint(points[1], out var ex, out var ey))
                    {
                        var segments = Segments((currentX, currentY), (c1x, c1y), (ex, ey));
                        for (var i = 1; i <= segments; i++)
                        {
                            var t = i / (double) segments;
                            var omt = 1 - t;
                            var x = omt * omt * currentX +
                                    2 * omt * t * c1x +
                                    t * t * ex;
                            var y = omt * omt * currentY +
                                    2 * omt * t * c1y +
                                    t * t * ey;
                            contour.Add((x, y));
                        }

                        currentX = ex;
                        currentY = ey;
                    }

                    break;
                }
                case A.CloseShapePath:
                    Flush();
                    break;
            }
        }

        Flush();
    }

    const int bezierFlattenSegments = 12;

    // With a known size: the longest chord a flattened curve keeps. On a 360pt-radius arc a 4pt chord
    // strays 0.006pt from the curve, far under a pixel at any DPI the converters render.
    const double flattenStepPoints = 4;

    const int maxFlattenSegments = 128;

    /// <summary>
    /// Reads rotation (degrees clockwise) and flip flags from an <c>a:xfrm</c>. Rotation is
    /// stored in 60,000ths of a degree on <c>@rot</c>; <c>@flipH</c>/<c>@flipV</c> are booleans.
    /// </summary>
    public static (double RotationDegrees, bool FlipHorizontal, bool FlipVertical) ExtractTransform(A.Transform2D? xfrm)
    {
        if (xfrm == null)
        {
            return (0, false, false);
        }

        var rotation = xfrm.Rotation?.Value is { } rot ? rot / 60000.0 : 0;
        return (rotation, xfrm.HorizontalFlip?.Value == true, xfrm.VerticalFlip?.Value == true);
    }

    /// <summary>
    /// Parses a shape within a group, applying group transforms to get individual shape dimensions.
    /// Filters out decorative shapes (those with complex bezier paths).
    /// </summary>
    static FloatingShapeElement? ParseGroupedShape(
        WPS.WordprocessingShape wsp,
        ThemeColors? themeColors,
        AnchorPositioning positioning,
        long chOffX, long chOffY,
        double scaleX, double scaleY,
        MainDocumentPart? mainPart,
        Func<OpenXmlPart, byte[]>? partBytes,
        (double Left, double Top, double Width, double Height)? groupFrame = null)
    {
        var shapeProps = wsp.GetFirstChild<WPS.ShapeProperties>();
        if (shapeProps == null)
        {
            return null;
        }

        // Filter out decorative shapes (complex paths with curves)
        if (IsDecorativeShape(shapeProps))
        {
            return null;
        }

        // Get shape transform first (needed for both fill types)
        var xfrm = shapeProps.GetFirstChild<A.Transform2D>();
        if (xfrm == null)
        {
            return null;
        }

        var off = xfrm.Offset;
        var ext = xfrm.Extents;
        if (off == null || ext == null)
        {
            return null;
        }

        // Shape position in child coordinates (relative to group)
        long shapeX = off.X ?? 0;
        long shapeY = off.Y ?? 0;
        long shapeCx = ext.Cx ?? 0;
        long shapeCy = ext.Cy ?? 0;

        if (shapeCx == 0 || shapeCy == 0)
        {
            return null;
        }

        // Apply group transform: scale and translate
        // Position: (shapePos - childOffset) * scale, then convert to points
        var xPt = ((shapeX - chOffX) * scaleX).EmuToPoints();
        var yPt = ((shapeY - chOffY) * scaleY).EmuToPoints();
        var widthPt = (shapeCx * scaleX).EmuToPoints();
        var heightPt = (shapeCy * scaleY).EmuToPoints();

        var (lineColor, lineWidth, lineAlpha) = ExtractLineStyle(wsp, shapeProps, themeColors);
        var preset = ExtractPresetShape(shapeProps);
        var subpaths = ExtractSubpaths(shapeProps)
                       ?? PresetShapeGeometry.TryBuild(shapeProps.GetFirstChild<A.PresetGeometry>(), widthPt, heightPt);
        var layers = Layers(shapeProps, widthPt, heightPt);
        var (rotation, flipH, flipV) = ExtractTransform(xfrm);

        // A gradient still runs over the whole of a shape cut below
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? fillOutline = null;

        // Word cuts group children at the group's frame; both boxes share the anchor's
        // coordinate space, so the clip is plain geometry on the unit-square contours.
        // Rotated shapes' contours turn about their centre at render and are left unclipped.
        if (groupFrame is { } frame &&
            rotation == 0)
        {
            var contours = subpaths ?? [[(0d, 0d), (1d, 0d), (1d, 1d), (0d, 1d)]];
            var clipped = GroupFrameClipper.Clip(
                contours,
                positioning.HorizontalPositionPoints + xPt,
                positioning.VerticalPositionPoints + yPt,
                widthPt,
                heightPt,
                frame.Left,
                frame.Top,
                frame.Width,
                frame.Height);
            if (clipped.Count == 0)
            {
                return null;
            }

            if (!ReferenceEquals(clipped, contours))
            {
                fillOutline = contours;
                subpaths = clipped;
                layers = null;
            }
        }

        var solidFill = shapeProps.GetFirstChild<A.SolidFill>();
        if (solidFill != null)
        {
            var fillColorHex = ExtractSolidFillColor(solidFill, themeColors);
            if (fillColorHex != null)
            {
                return new()
                {
                    WidthPoints = widthPt,
                    HeightPoints = heightPt,
                    RelativeHeight = positioning.RelativeHeight,
                    LayoutInCell = positioning.LayoutInCell,
                    HorizontalPositionPoints = positioning.HorizontalPositionPoints + xPt,
                    VerticalPositionPoints = positioning.VerticalPositionPoints + yPt,
                    HorizontalAnchor = positioning.HorizontalAnchor,
                    VerticalAnchor = positioning.VerticalAnchor,
                    BehindText = true,
                    // Percent sizing intentionally not propagated to grouped sub-shapes:
                    // they're already sized by the group's EMU transform (scaleX/scaleY),
                    // so applying the anchor's pctWidth/pctHeight on top would double-scale.
                    FillColorHex = fillColorHex,
                    FillAlpha = ExtractSolidFillAlpha(solidFill),
                    LineColorHex = lineColor,
                    LineWidthPoints = lineWidth,
                    LineAlpha = lineAlpha,
                    Preset = preset,
                    Subpaths = subpaths,
                    Layers = layers,
                    RotationDegrees = rotation,
                    FlipHorizontal = flipH,
                    FlipVertical = flipV
                };
            }
        }

        // Gradient and pattern fills. The standalone branch has read a:gradFill from the start,
        // but every corpus gradient sits on a GROUP child (labels/04's 90° accent bars,
        // cover-letters/06's banner segments) — this path dropped them and the walk
        // flattened them to the fillRef colour. Faithful geometry only: the renderers fill
        // gradients through parsed contours or a plain rect/ellipse preset, and an unbuilt
        // preset would paint its BOUNDING BOX (labels/04's hexagon accents drew as saturated
        // gradient boxes over Word's soft hexagons — worse than absent).
        if (subpaths != null || HasStrokeablePresetOutline(shapeProps))
        {
            var (gradient, pattern, fillColorHex) = ExtractPaintedFill(shapeProps, themeColors);
            if (fillColorHex != null)
            {
                return new()
                {
                    WidthPoints = widthPt,
                    HeightPoints = heightPt,
                    RelativeHeight = positioning.RelativeHeight,
                    LayoutInCell = positioning.LayoutInCell,
                    HorizontalPositionPoints = positioning.HorizontalPositionPoints + xPt,
                    VerticalPositionPoints = positioning.VerticalPositionPoints + yPt,
                    HorizontalAnchor = positioning.HorizontalAnchor,
                    VerticalAnchor = positioning.VerticalAnchor,
                    BehindText = true,
                    // Percent sizing intentionally not propagated — see solid-fill branch.
                    FillOutline = fillOutline,
                    Gradient = gradient,
                    Pattern = pattern,
                    FillColorHex = fillColorHex,
                    LineColorHex = lineColor,
                    LineWidthPoints = lineWidth,
                    LineAlpha = lineAlpha,
                    Preset = preset,
                    Subpaths = subpaths,
                    Layers = layers,
                    RotationDegrees = rotation,
                    FlipHorizontal = flipH,
                    FlipVertical = flipV
                };
            }
        }

        // Try blip fill (image fill)
        var blipFill = shapeProps.GetFirstChild<A.BlipFill>();
        if (blipFill != null &&
            mainPart != null)
        {
            var (imageData, contentType) = ExtractBlipFillImage(blipFill, mainPart, partBytes);
            if (imageData != null)
            {
                return new()
                {
                    WidthPoints = widthPt,
                    HeightPoints = heightPt,
                    RelativeHeight = positioning.RelativeHeight,
                    LayoutInCell = positioning.LayoutInCell,
                    HorizontalPositionPoints = positioning.HorizontalPositionPoints + xPt,
                    VerticalPositionPoints = positioning.VerticalPositionPoints + yPt,
                    HorizontalAnchor = positioning.HorizontalAnchor,
                    VerticalAnchor = positioning.VerticalAnchor,
                    BehindText = true,
                    // Percent sizing intentionally not propagated — see solid-fill branch.
                    ImageData = imageData,
                    ImageContentType = contentType,
                    ImageOpacity = BlipReader.ReadBlipOpacity(blipFill.GetFirstChild<A.Blip>()),
                    ImageCrop = BlipReader.ReadCrop(blipFill),
                    ImageTile = BlipReader.ReadTile(blipFill, imageData),
                    LineColorHex = lineColor,
                    LineWidthPoints = lineWidth,
                    LineAlpha = lineAlpha,
                    Preset = preset,
                    Subpaths = subpaths,
                    Layers = layers,
                    RotationDegrees = rotation,
                    FlipHorizontal = flipH,
                    FlipVertical = flipV
                };
            }
        }

        return TryBuildOutlineOnlyShape(wsp, shapeProps, positioning, widthPt, heightPt,
            xPt, yPt, lineColor, lineWidth, lineAlpha, preset, subpaths, layers, rotation, flipH, flipV);
    }

    /// <summary>
    /// Determines if a shape is too complex / degenerate to render as a fillable polygon.
    /// Bezier curves are now flattened into contour points by <see cref="ExtractSubpaths"/>,
    /// so the only remaining filter is for ArcTo paths (unsupported flattening) and degenerate
    /// thin-line aspect ratios that would render as a line rather than a shape.
    /// </summary>
    static bool IsDecorativeShape(WPS.ShapeProperties shapeProps)
    {
        // Custom geometries with ArcTo segments aren't supported by the polygon flattener;
        // its parameter set differs from the de Casteljau bezier walk we use everywhere else.
        var custGeom = shapeProps.GetFirstChild<A.CustomGeometry>();
        if (custGeom?.Descendants<A.ArcTo>().Any() == true)
        {
            return true;
        }

        // Check aspect ratio as a backup heuristic
        var xfrm = shapeProps.GetFirstChild<A.Transform2D>();
        if (xfrm?.Extents != null)
        {
            long cx = xfrm.Extents.Cx ?? 0;
            long cy = xfrm.Extents.Cy ?? 0;

            if (cx > 0 &&
                cy > 0)
            {
                var aspectRatio = (double) cx / cy;
                // Very thin lines (width > 50x height) are likely decorative
                if (aspectRatio > 50)
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>
    /// Extracts the alpha (opacity) value from a solid fill element, or another that holds a colour, as a
    /// 0.0–1.0 ratio. Reads `a:alpha` under either the srgbClr or schemeClr child, or the solidFill itself.
    /// Returns 1.0 (fully opaque) if no alpha is set.
    /// </summary>
    public static double ExtractSolidFillAlpha(OpenXmlElement solidFill)
    {
        var alphaElement = solidFill.Descendants<A.Alpha>().FirstOrDefault();
        if (alphaElement?.Val?.HasValue == true)
        {
            return alphaElement.Val.Value / 100000.0;
        }

        return 1.0;
    }

    /// <summary>
    /// Extracts the color from a solid fill element.
    /// </summary>
    /// <summary>
    /// Resolves the colour a container element declares. Typed as <see cref="OpenXmlElement"/> rather
    /// than <c>a:solidFill</c> because DrawingML puts a colour child under several different parents —
    /// <c>a:solidFill</c>, and the <c>a:fillRef</c>/<c>a:lnRef</c> style references PowerPoint shapes
    /// lean on heavily — and the resolution is identical for all of them.
    /// </summary>
    public static string? ExtractSolidFillColor(OpenXmlElement solidFill, ThemeColors? themeColors)
    {
        // Try RGB color first
        var rgbColor = solidFill.GetFirstChild<A.RgbColorModelHex>();
        if (rgbColor?.Val?.HasValue == true)
        {
            return ApplyLiteralColorTransforms(rgbColor.Val.Value!, rgbColor);
        }

        // Try scheme color (theme-based)
        var schemeClr = solidFill.GetFirstChild<A.SchemeColor>();
        if (schemeClr?.Val?.HasValue == true &&
            themeColors != null)
        {
            // Get the actual XML value (e.g., "tx2" not "Text2")
            var schemeValue = ((IEnumValue) schemeClr.Val.Value).Value;

            // A shape less than 5% opaque is skipped
            var alphaEl = schemeClr.GetFirstChild<A.Alpha>();
            if (alphaEl?.Val is {HasValue: true, Value: < 5000})
            {
                return null;
            }

            var transforms = ExtractColorTransforms(schemeClr);

            return themeColors.ResolveColor(schemeValue, transforms);
        }

        // A preset colour by name — Word writes a text box's black frame as prstClr black.
        var presetClr = solidFill.GetFirstChild<A.PresetColor>();
        if (presetClr?.Val?.HasValue == true &&
            PresetColors.Hex(((IEnumValue) presetClr.Val.Value).Value) is { } preset)
        {
            return ApplyLiteralColorTransforms(preset, presetClr);
        }

        return null;
    }

    /// <summary>
    /// The pattern of an a:pattFill. What it leaves out is what Office draws: pct5 for no pattern, black for
    /// no foreground and white for no background (PowerPoint 16, 2026-12-24).
    /// </summary>
    public static PatternFill ExtractPatternFill(A.PatternFill pattFill, ThemeColors? themeColors)
    {
        var pattern = new PatternFill
        {
            Preset = pattFill.Preset?.InnerText ?? "pct5"
        };
        if (pattFill.ForegroundColor is { } fore)
        {
            pattern = pattern with
            {
                ForeColorHex = ExtractSolidFillColor(fore, themeColors) ?? pattern.ForeColorHex,
                ForeAlpha = ExtractSolidFillAlpha(fore)
            };
        }

        if (pattFill.BackgroundColor is { } back)
        {
            pattern = pattern with
            {
                BackColorHex = ExtractSolidFillColor(back, themeColors) ?? pattern.BackColorHex,
                BackAlpha = ExtractSolidFillAlpha(back)
            };
        }

        return pattern;
    }

    /// <summary>
    /// A shape's own gradient or pattern, with the plain colour that stands for it where only a colour is
    /// read; all null where its properties hold neither.
    /// </summary>
    public static (GradientFill? Gradient, PatternFill? Pattern, string? ColorHex) ExtractPaintedFill(OpenXmlElement shapeProperties, ThemeColors? themeColors)
    {
        if (shapeProperties.GetFirstChild<A.GradientFill>() is { } gradFill &&
            ExtractGradientFill(gradFill, themeColors, shapeProperties) is { } gradient)
        {
            return (gradient, null, gradient.StartColorHex);
        }

        if (shapeProperties.GetFirstChild<A.PatternFill>() is { } pattFill)
        {
            var pattern = ExtractPatternFill(pattFill, themeColors);
            return (null, pattern, pattern.Average());
        }

        return (null, null, null);
    }

    /// <summary>
    /// Extracts the gradient of an a:gradFill: its stops, laid out as Office blends them
    /// (<see cref="GradientBlend"/>), and its angle or its path. Without either Office runs it from left to
    /// right. Null where its first or last colour cannot be read.
    /// <paramref name="shapeProperties"/> are the shape's, where the caller has them to hand, whose geometry
    /// a gradient along the shape's outline goes by (<see cref="ShapeGradientPath.In"/>).
    /// </summary>
    public static GradientFill? ExtractGradientFill(A.GradientFill gradFill, ThemeColors? themeColors, OpenXmlElement? shapeProperties = null)
    {
        var stopList = gradFill.GetFirstChild<A.GradientStopList>();
        if (stopList == null)
        {
            return null;
        }

        var stops = stopList.Elements<A.GradientStop>()
            .Where(_ => _.Position?.HasValue == true)
            .OrderBy(_ => _.Position!.Value)
            .ToList();

        if (stops.Count < 2)
        {
            return null;
        }

        var first = ExtractGradientStopColor(stops[0], themeColors);
        var last = ExtractGradientStopColor(stops[^1], themeColors);
        if (first == null || last == null)
        {
            return null;
        }

        var firstAlpha = ExtractGradientStopAlpha(stops[0]);
        var lastAlpha = ExtractGradientStopAlpha(stops[^1]);

        // a:lin/@ang is in 60000ths of a degree, measured clockwise from horizontal-X-axis.
        var lin = gradFill.GetFirstChild<A.LinearGradientFill>();
        var angle = lin?.Angle?.Value is { } ang ? ang / 60000.0 : 0.0;

        // Every stop is kept where the gradient is more than its two ends.
        List<GradientStop>? all = null;
        if (stops.Count > 2 ||
            stops[0].Position!.Value != 0 ||
            stops[^1].Position!.Value != 100000)
        {
            all = [];
            foreach (var stop in stops)
            {
                if (ExtractGradientStopColor(stop, themeColors) is { } color)
                {
                    all.Add(new(Math.Clamp(stop.Position!.Value / 100000.0, 0, 1), color, ExtractGradientStopAlpha(stop)));
                }
            }
        }

        var gradient = new GradientFill
        {
            StartColorHex = first,
            EndColorHex = last,
            DirectionDegrees = angle,
            Scaled = lin?.Scaled?.Value == true,
            StartAlpha = firstAlpha,
            EndAlpha = lastAlpha,
            Stops = all
        };
        return ShapeGradientPath.In(GradientBlend.AsDrawn(ShapeGradientPath.Read(gradient, gradFill)), shapeProperties);
    }

    // a:alpha under the stop colour, in 1/1000 of a percent (100000 = opaque); absent means opaque.
    static double ExtractGradientStopAlpha(A.GradientStop stop)
    {
        var alpha = stop.Descendants<A.Alpha>().FirstOrDefault();
        if (alpha?.Val?.HasValue == true)
        {
            return Math.Clamp(alpha.Val.Value / 100000.0, 0, 1);
        }

        return 1;
    }

    static string? ExtractGradientStopColor(A.GradientStop stop, ThemeColors? themeColors)
    {
        var rgb = stop.GetFirstChild<A.RgbColorModelHex>();
        if (rgb?.Val?.HasValue == true)
        {
            return rgb.Val.Value;
        }

        var scheme = stop.GetFirstChild<A.SchemeColor>();
        if (scheme?.Val?.HasValue == true &&
            themeColors != null)
        {
            var schemeValue = ((IEnumValue) scheme.Val.Value).Value;
            var transforms = ExtractColorTransforms(scheme);
            return themeColors.ResolveColor(schemeValue, transforms);
        }

        return null;
    }

    // The a:blip extension that carries the vector original of a picture (asvg:svgBlip).
    const string svgBlipExtensionUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    /// <summary>
    /// The picture a <c>pic</c> element's blip fill shows, in the model's terms: when the blip
    /// carries an <c>asvg:svgBlip</c> the SVG is the picture and the blip's own raster the fallback
    /// beside it, exactly as <c>DocumentParser.ReadBlipImage</c> has it for a Word picture;
    /// without one the raster is the picture. The raster is optional beside an SVG — PowerPoint
    /// saves pictures whose <c>a:blip</c> has no <c>r:embed</c> at all, only the extension — and
    /// such a picture was dropped outright while this read <see cref="ExtractBlipFillImage"/>
    /// alone.
    /// </summary>
    public static (byte[]? Data, string? ContentType, byte[]? RasterFallbackData, string? RasterFallbackContentType) ExtractPicture(OpenXmlElement blipFill, OpenXmlPart hostPart, Func<OpenXmlPart, byte[]> partBytes)
    {
        var (raster, rasterContentType) = ExtractBlipFillImage(blipFill, hostPart, partBytes);
        var extension = blipFill.GetFirstChild<A.Blip>()?
            .Descendants()
            .FirstOrDefault(_ => _.LocalName == "ext" &&
                                 _.AttributeValue("uri") == svgBlipExtensionUri);
        if (extension?.Descendants().FirstOrDefault(_ => _.LocalName == "svgBlip")?.AttributeValue("embed") is not { } svgEmbed ||
            !hostPart.TryGetPartById(svgEmbed, out var svgPart) ||
            partBytes(svgPart) is not {Length: > 0} svg)
        {
            return (raster, rasterContentType, null, null);
        }

        return (svg, SvgDrawing.ContentType, raster, rasterContentType);
    }

    /// <summary>
    /// Extracts image data from a blip fill element. <paramref name="partBytes"/> is the
    /// caller's per-parse part-buffer cache, so repeated references share one array.
    /// <paramref name="hostPart"/> is only a relationship resolver, so it is the part that OWNS the
    /// blip — the main document part for a body drawing, a header part for a header one, a slide part
    /// for a PowerPoint shape.
    /// </summary>
    public static (byte[]? ImageData, string? ContentType) ExtractBlipFillImage(OpenXmlElement blipFill, OpenXmlPart hostPart, Func<OpenXmlPart, byte[]>? partBytes)
    {
        var blip = blipFill.GetFirstChild<A.Blip>();
        if (blip == null)
        {
            return (null, null);
        }

        var embedAttribute = blip.Embed?.Value;
        if (string.IsNullOrEmpty(embedAttribute))
        {
            return (null, null);
        }

        if (hostPart.PartOrNull(embedAttribute) is not ImagePart imagePart)
        {
            return (null, null);
        }

        byte[] imageData;
        if (partBytes != null)
        {
            imageData = partBytes(imagePart);
        }
        else
        {
            using var stream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            imageData = ms.ToArray();
        }

        if (imageData.Length == 0)
        {
            return (null, null);
        }

        return (imageData, imagePart.ContentType);
    }

    /// <summary>
    /// Applies any <c>lumMod</c>/<c>lumOff</c>/<c>satMod</c>/<c>satOff</c>/<c>tint</c>/<c>shade</c>
    /// child of a literal colour element (<c>a:srgbClr</c>, <c>a:sysClr</c>) to its RGB value. A
    /// theme colour runs the same transforms over a palette entry via <see cref="ThemeColors"/>;
    /// both go through the one model in <see cref="ColorTransforms.ApplyTo"/>, because the
    /// transform means the same thing whichever kind of colour declared it.
    /// </summary>
    public static string ApplyLiteralColorTransforms(string hexColor, OpenXmlElement colorElement) =>
        ExtractColorTransforms(colorElement).ApplyTo(hexColor);

    /// <summary>
    /// Reads the transform children of a colour element IN DOCUMENT ORDER, which is the order Word
    /// applies them in — a <c>lumMod</c> before a <c>shade</c> gives a different colour from the
    /// same pair reversed. Repeats are kept rather than collapsed: the corpus carries colours with
    /// nine <c>lumMod</c>/<c>satMod</c>/<c>tint</c> triples in a row, and reading only the first of
    /// each (as this did while it returned a flat property bag) dropped the rest.
    /// </summary>
    public static ColorTransforms ExtractColorTransforms(OpenXmlElement colorElement)
    {
        List<ColorTransform>? operations = null;
        foreach (var child in colorElement.ChildElements)
        {
            ColorTransformKind kind;
            switch (child)
            {
                case A.Shade:
                    kind = ColorTransformKind.Shade;
                    break;
                case A.Tint:
                    kind = ColorTransformKind.Tint;
                    break;
                case A.LuminanceModulation:
                    kind = ColorTransformKind.LumMod;
                    break;
                case A.LuminanceOffset:
                    kind = ColorTransformKind.LumOff;
                    break;
                case A.SaturationModulation:
                    kind = ColorTransformKind.SatMod;
                    break;
                case A.SaturationOffset:
                    kind = ColorTransformKind.SatOff;
                    break;
                // a:alpha is opacity, not a colour transform - ExtractAlpha reads it separately.
                default:
                    continue;
            }

            if (child.GetAttributes().AttributeValue("val") is not { } raw ||
                !int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value))
            {
                continue;
            }

            operations ??= [];
            operations.Add(ColorTransform.FromOoxml(kind, value));
        }

        if (operations == null)
        {
            return new();
        }

        return new()
        {
            Operations = operations
        };
    }
}
