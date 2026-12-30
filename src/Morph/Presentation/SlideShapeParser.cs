using A = OfficeOpenXml.Drawing;
using P = OfficeOpenXml.Presentation;

/// <summary>
/// Walks a slide's <c>p:spTree</c> and emits one absolutely-positioned float per shape.
///
/// A slide is a fixed canvas of absolutely-positioned DrawingML, which is exactly what the shared
/// layout engine already models as a body float — so nothing here is slide-specific below the model:
/// <c>p:sp</c> becomes a <see cref="FloatingTextBoxElement"/> or <see cref="FloatingShapeElement"/>,
/// <c>p:pic</c> a <see cref="FloatingImageElement"/>, and <c>p:grpSp</c> recurses under a composed
/// <see cref="SlideTransform"/>.
///
/// <b>Anchoring is load-bearing and non-obvious.</b> Floats use <see cref="HorizontalAnchor.Page"/>
/// but <see cref="VerticalAnchor.Paragraph"/>, not <c>VerticalAnchor.Page</c>. A page-anchored float
/// is treated by the fragmenter as having an absolute Y, so it parks in its pending queue and binds
/// to a page only when a visible line or row lands (<c>Fragmenter.AddBodyFloat</c> /
/// <c>ResolvePendingFloats</c>). A slide has no flow content at all, so every deck's shapes would
/// collapse onto the last page. A paragraph anchor binds immediately to the page being built, and
/// because slide <see cref="PageSettings"/> carry zero margins the flow cursor sits at 0 and never
/// moves — so <c>y + offset</c> is exactly the absolute slide coordinate.
/// </summary>
sealed class SlideShapeParser(
    ThemeColors? themeColors,
    ThemeFonts? themeFonts,
    string defaultFont,
    Func<OpenXmlPart, byte[]> partBytes,
    double slideWidthPoints,
    double slideHeightPoints,
    TableStylesPart? tableStylesPart,
    ThemePart? themePart = null,
    CultureInfo? culture = null)
{
    readonly DrawingTextParser textParser = new(themeColors, themeFonts, defaultFont);
    readonly ChartReader chartReader = new(themeColors, themeFonts, culture, onSlide: true);
    readonly ThemeFillStyles fillStyles = new(themePart, themeColors);

    // The slide's background, which a shape with p:sp/@useBgFill takes as its own fill. Set per slide.
    DocumentElement? slideBackground;

    /// <summary>
    /// Emits the slide's shapes in <c>spTree</c> order. Paint order is document order, which is also
    /// PowerPoint's z-order, so <see cref="FloatingShapeElement.RelativeHeight"/> is the running
    /// ordinal rather than anything read from the file.
    /// </summary>
    public List<DocumentElement> ParseSlide(SlidePart slidePart, SlidePlaceholders placeholders, OpenXmlElement? defaultTextStyle)
    {
        var elements = new List<DocumentElement>();
        var tree = slidePart.Slide?.CommonSlideData?.ShapeTree;
        if (tree == null)
        {
            return elements;
        }

        var layoutPart = slidePart.SlideLayoutPart;
        var masterPart = layoutPart?.SlideMasterPart;
        var master = masterPart?.SlideMaster;
        var ordinal = 0u;

        // Bottom to top: background, then the master's decoration, then the layout's, then the
        // slide's own shapes. Emission order is paint order.
        slideBackground = ResolveBackground(slidePart, layoutPart, masterPart, ordinal);
        if (slideBackground != null)
        {
            elements.Add(slideBackground);
            ordinal++;
        }

        // A layout may suppress the master's decoration (p:sldLayout/@showMasterSp), and a slide may
        // suppress whatever it inherits (p:sld/@showMasterShapes); both default to true.
        if (slidePart.Slide?.ShowMasterShapes?.Value != false &&
            layoutPart?.SlideLayout?.ShowMasterShapes?.Value != false)
        {
            WalkDecoration(master?.CommonSlideData?.ShapeTree, masterPart, placeholders, defaultTextStyle, master, elements, ref ordinal);
        }

        WalkDecoration(layoutPart?.SlideLayout?.CommonSlideData?.ShapeTree, layoutPart, placeholders, defaultTextStyle, master, elements, ref ordinal);

        Walk(tree, SlideTransform.Identity, slidePart, placeholders, defaultTextStyle, master, elements, ref ordinal);
        return elements;
    }

    /// <summary>
    /// Emits a layout's or master's own decoration — rules, frames, banners, background art.
    ///
    /// Placeholders are skipped deliberately. A layout or master placeholder is a template slot, and
    /// its text is prompt text PowerPoint never renders; the slide's own placeholder shape is what
    /// carries real content, inheriting geometry and style from these through
    /// <see cref="SlidePlaceholders"/>. Emitting them here would draw every deck's prompt text
    /// twice over.
    /// </summary>
    void WalkDecoration(
        OpenXmlElement? tree,
        OpenXmlPart? hostPart,
        SlidePlaceholders placeholders,
        OpenXmlElement? defaultTextStyle,
        P.SlideMaster? master,
        List<DocumentElement> elements,
        ref uint ordinal)
    {
        if (tree == null)
        {
            return;
        }

        foreach (var child in tree.ChildElements)
        {
            if (Hidden(child) ||
                (child is P.Shape shape &&
                 SlidePlaceholders.Placeholder(shape) != null))
            {
                continue;
            }

            if (child is P.Picture or P.Shape or P.GroupShape or P.ConnectionShape)
            {
                WalkOne(child, hostPart, placeholders, defaultTextStyle, master, elements, ref ordinal);
            }
        }
    }

    /// <summary>
    /// The full-bleed shape or picture standing in for the slide's background fill, or null when nothing
    /// in the chain declares one. <c>p:bg</c> resolves slide → layout → master, first declaration winning.
    /// </summary>
    DocumentElement? ResolveBackground(SlidePart slidePart, SlideLayoutPart? layoutPart, SlideMasterPart? masterPart, uint ordinal)
    {
        var (background, hostPart) =
            slidePart.Slide?.CommonSlideData?.Background is { } own ? (own, slidePart) :
            layoutPart?.SlideLayout?.CommonSlideData?.Background is { } layouts ? (layouts, layoutPart) :
            (masterPart?.SlideMaster?.CommonSlideData?.Background, (OpenXmlPart?) masterPart);
        if (background == null)
        {
            return null;
        }

        // Either a direct fill (p:bgPr) or a reference into the theme's background fill styles
        // (p:bgRef), whose own child is the colour to use.
        var properties = background.GetFirstChild<P.BackgroundProperties>();
        var reference = background.GetFirstChild<P.BackgroundStyleReference>();
        var slide = new ResolvedBox(0, 0, slideWidthPoints, slideHeightPoints, 0, false, false);
        if (properties?.GetFirstChild<A.BlipFill>() is { } picture)
        {
            return PictureFilled(picture, null, hostPart, slide, ordinal);
        }

        var index = reference?.Index?.Value;
        if (reference != null &&
            ShapeParser.ExtractSolidFillColor(reference, themeColors) is { } referenced &&
            fillStyles.Fill(index, referenced) is A.BlipFill themePicture &&
            PictureFilled(themePicture, null, themePart, slide, ordinal) is { } drawn)
        {
            return drawn;
        }

        var fill = reference != null
            ? fillStyles.Resolve(reference, index)
            : ResolveFill(properties, null);
        if (fill.IsNone)
        {
            return null;
        }

        return new FloatingShapeElement
        {
            WidthPoints = slideWidthPoints,
            HeightPoints = slideHeightPoints,
            HorizontalPositionPoints = 0,
            VerticalPositionPoints = 0,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            FillColorHex = fill.ColorHex,
            FillAlpha = fill.Alpha,
            Gradient = fill.Gradient,
            Pattern = fill.Pattern,
            RelativeHeight = ordinal
        };
    }

    void Walk(
        OpenXmlElement tree,
        SlideTransform transform,
        OpenXmlPart? hostPart,
        SlidePlaceholders placeholders,
        OpenXmlElement? defaultTextStyle,
        P.SlideMaster? master,
        List<DocumentElement> elements,
        ref uint ordinal)
    {
        foreach (var child in tree.ChildElements)
        {
            // A shape hidden in the selection pane (cNvPr/@hidden) is not drawn: business-cards-
            // horizontal-layout keeps a "Business Cards" title on its slide, hidden
            if (Hidden(child))
            {
                continue;
            }

            WalkOne(child, hostPart, placeholders, defaultTextStyle, master, elements, ref ordinal, transform);
        }
    }

    // Whether a shape, picture, connector, frame or group says cNvPr hidden="1"
    internal static bool Hidden(OpenXmlElement child)
    {
        var properties = child.FirstChild?.LocalName.StartsWith("nv", StringComparison.Ordinal) == true
            ? child.FirstChild.FirstChild
            : null;
        return properties is {LocalName: "cNvPr"} &&
               properties.GetAttributes()
                   .Any(_ => _ is
                   {
                       LocalName: "hidden",
                       Value: "1" or "true"
                   });
    }

    void WalkOne(
        OpenXmlElement child,
        OpenXmlPart? hostPart,
        SlidePlaceholders placeholders,
        OpenXmlElement? defaultTextStyle,
        P.SlideMaster? master,
        List<DocumentElement> elements,
        ref uint ordinal,
        SlideTransform transform = default)
    {
        if (transform == default)
        {
            transform = SlideTransform.Identity;
        }

        {
            switch (child)
            {
                // A line drawn as a p:sp draws its arrowheads as a connector does.
                case P.Shape shape when IsDecoratedLine(shape):
                    foreach (var element in ParseLine(shape.ShapeProperties, shape.ShapeStyle, transform, ordinal))
                    {
                        elements.Add(element);
                        ordinal++;
                    }

                    break;

                case P.Shape shape:
                {
                    var picture = ShapePicture(shape, transform, placeholders, hostPart, ordinal);
                    var parsed = ParseShape(shape, transform, placeholders, defaultTextStyle, master, ordinal, hostPart, picture != null);
                    if (parsed != null &&
                        HardShadow(placeholders.ResolveEffectSource(shape), parsed) is { } shadow)
                    {
                        elements.Add(shadow);
                    }

                    if (picture != null)
                    {
                        elements.Add(picture);
                    }

                    if (parsed != null)
                    {
                        elements.Add(parsed);
                    }

                    if (picture != null ||
                        parsed != null)
                    {
                        ordinal++;
                    }

                    break;
                }

                case P.Picture picture:
                    if (ParsePicture(picture, transform, hostPart, placeholders, ordinal) is { } image)
                    {
                        if (image is FloatingImageElement floating &&
                            PictureFill(picture, placeholders, floating, ordinal) is { } backdrop)
                        {
                            elements.Add(backdrop);
                        }

                        elements.Add(image);
                        ordinal++;
                    }

                    break;

                // A connection shape is a line: no fill, an outline, and geometry that is just the
                // diagonal of its box. Templates use them for rules and frames — the four coral
                // frame lines on the memo layout are cxnSp, not sp.
                case P.ConnectionShape connector:
                    foreach (var element in ParseLine(connector.ShapeProperties, connector.ShapeStyle, transform, ordinal))
                    {
                        elements.Add(element);
                        ordinal++;
                    }

                    break;

                case P.GraphicFrame frame:
                    foreach (var element in ParseGraphicFrame(frame, transform, hostPart, ordinal))
                    {
                        elements.Add(element);
                        ordinal++;
                    }

                    break;

                case P.GroupShape group:
                {
                    // a:grpFill in a member takes the nearest group's own fill
                    var outerFill = groupFillSource;
                    if (group.GroupShapeProperties is { } own &&
                        (own.GetFirstChild<A.NoFill>() != null ||
                         own.GetFirstChild<A.SolidFill>() != null ||
                         own.GetFirstChild<A.GradientFill>() != null ||
                         own.GetFirstChild<A.PatternFill>() != null))
                    {
                        groupFillSource = own;
                    }

                    Walk(
                        group,
                        transform.Compose(group.GroupShapeProperties?.TransformGroup),
                        hostPart,
                        placeholders,
                        defaultTextStyle,
                        master,
                        elements,
                        ref ordinal);
                    groupFillSource = outerFill;
                    break;
                }
            }
        }
    }

    /// <summary>
    /// A shape's outer shadow when it is drawn hard — no <c>blurRad</c> — as a copy of the shape's
    /// outline behind it: grown by <c>sx</c>/<c>sy</c> about the point <c>algn</c> names, moved
    /// <c>dist</c> along <c>dir</c>, in the shadow's colour. sketchlines' title blob stands on a halo
    /// of its own white at half alpha, 107% of its size about its centre. A blurred shadow is left
    /// out: a hard copy of a soft one reads worse than none.
    /// </summary>
    DocumentElement? HardShadow(OpenXmlElement? effectSource, DocumentElement parsed)
    {
        if (effectSource?.GetFirstChild<A.EffectList>()?.GetFirstChild<A.OuterShadow>() is not { } shadow ||
            shadow.BlurRadius?.Value is > 0 ||
            ShapeParser.ExtractSolidFillColor(shadow, themeColors) is not { } color)
        {
            return null;
        }

        var (x, y, width, height, rotation, subpaths, ordinal) = parsed switch
        {
            FloatingTextBoxElement box => (box.HorizontalPositionPoints, box.VerticalPositionPoints, box.WidthPoints, box.HeightPoints, box.RotationDegrees, box.Subpaths, box.RelativeHeight),
            FloatingShapeElement shape => (shape.HorizontalPositionPoints, shape.VerticalPositionPoints, shape.WidthPoints, shape.HeightPoints, shape.RotationDegrees, shape.Subpaths, shape.RelativeHeight),
            _ => (0d, 0d, 0d, 0d, 0d, null, 0u)
        };
        if (width <= 0 ||
            height <= 0 ||
            (parsed is FloatingShapeElement {Preset: not PresetShape.Rect} && subpaths == null))
        {
            return null;
        }

        var scaleX = (shadow.HorizontalRatio?.Value ?? 100000) / 100000.0;
        var scaleY = (shadow.VerticalRatio?.Value ?? 100000) / 100000.0;
        var grownWidth = width * scaleX;
        var grownHeight = height * scaleY;

        // The fixed point of the growth: algn's letters say which edge holds, centre where none does
        var align = shadow.Alignment?.Value is { } value ? ((IEnumValue) value).Value : "b";
        var fixedX = align is "tl" or "l" or "bl" ? 0 : align is "tr" or "r" or "br" ? 1 : 0.5;
        var fixedY = align is "tl" or "t" or "tr" ? 0 : align is "bl" or "b" or "br" ? 1 : 0.5;
        var radians = (shadow.Direction?.Value ?? 0) / 60000.0 * Math.PI / 180;
        var distance = (shadow.Distance?.Value ?? 0) / OoxmlUnits.EmusPerPoint;

        return new FloatingShapeElement
        {
            WidthPoints = grownWidth,
            HeightPoints = grownHeight,
            HorizontalPositionPoints = x + (width - grownWidth) * fixedX + distance * Math.Cos(radians),
            VerticalPositionPoints = y + (height - grownHeight) * fixedY + distance * Math.Sin(radians),
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            FillColorHex = color,
            FillAlpha = shadow.Descendants<A.Alpha>().FirstOrDefault()?.Val?.Value / 100000.0 ?? 1,
            Preset = PresetShape.Rect,
            Subpaths = subpaths,
            RotationDegrees = rotation,
            RelativeHeight = ordinal
        };
    }

    DocumentElement? ParseShape(
        P.Shape shape,
        SlideTransform transform,
        SlidePlaceholders placeholders,
        OpenXmlElement? defaultTextStyle,
        P.SlideMaster? master,
        uint ordinal,
        OpenXmlPart? hostPart,
        bool pictureFilled)
    {
        var geometry = ResolveGeometry(placeholders.ResolveTransform(shape), transform);
        if (geometry is not { } box)
        {
            return null;
        }

        // The geometry may be a placeholder's up the chain, like the fill and outline below.
        var shapeProperties = placeholders.ResolveGeometrySource(shape);
        // useBgFill fills the shape with the slide's background: savon's title slide and luminous's
        // agenda stand their text on a white panel cut from a white background, which the shape's
        // style reference (accent1) would paint magenta, and its empty spPr not at all.
        // It is a window onto the background, which a gradient shows: over a grey ramp out from (20%, 30%)
        // of the slide, PowerPoint 16 fills an unturned, a turned and an elliptical shape each with the part
        // of the slide's own ramp behind it (2026-12-24).
        var fill = ShapeFill.None;
        var isWindow = false;
        if (shape.UseBackgroundFill?.Value == true)
        {
            if (slideBackground is FloatingShapeElement background)
            {
                isWindow = background.Gradient != null;
                fill = new(
                    background.FillColorHex,
                    background.FillAlpha,
                    background.Gradient == null
                        ? null
                        : background.Gradient with
                        {
                            TurnsWithShape = false
                        },
                    background.Pattern);
            }
        }
        else if (!pictureFilled)
        {
            fill = ResolveFill(placeholders.ResolveFillSource(shape), shape.ShapeStyle).In(shapeProperties);
        }

        // That of a picture is softened with it (ShapePicture)
        var softening = BlipReader.ReadSoftening(placeholders.ResolveEffectSource(shape));
        var line = pictureFilled && softening != null ? null : ResolveLine(shape, placeholders);

        if (HasVisibleText(shape.TextBody))
        {
            var chain = BuildChain(shape, placeholders, defaultTextStyle, master);
            var scale = FontScale(shape.TextBody);
            var (mirrored, rotation) = TextBoxTurn(box);
            var textFillOutline = isWindow
                ? GradientPlacement.PageOutline(slideWidthPoints, slideHeightPoints, box.X, box.Y, box.Width, box.Height, rotation, false, false)
                : null;
            return new FloatingTextBoxElement
            {
                Content = textParser.Parse(shape.TextBody!, chain, scale, TitleStyle(SlidePlaceholders.Placeholder(shape)), host: hostPart),
                WidthPoints = box.Width,
                HeightPoints = box.Height,
                HorizontalPositionPoints = box.X,
                VerticalPositionPoints = box.Y,
                HorizontalAnchor = HorizontalAnchor.Page,
                VerticalAnchor = VerticalAnchor.Paragraph,
                BackgroundColorHex = fill.ColorHex,
                BackgroundAlpha = fill.Alpha,
                Gradient = mirrored ? fill.Gradient?.Mirrored() : fill.Gradient,
                Pattern = fill.Pattern,
                FillOutline = textFillOutline,
                LineColorHex = line?.ColorHex,
                LineWidthPoints = line?.WidthPoints ?? 0,
                LineDashPattern = line?.Dashes,
                RoundCap = line?.RoundCap ?? false,
                LineJoin = line?.Join ?? default,
                Subpaths = Mirror(ShapeParser.TextBoxOutline(shapeProperties, box.Width, box.Height), mirrored),
                Layers = ShapeParser.Layers(shapeProperties, box.Width, box.Height)?
                    .Select(_ => _ with
                    {
                        Subpaths = Mirror(_.Subpaths, mirrored)
                    })
                    .ToList(),
                Softening = softening,
                RotationDegrees = rotation,
                RelativeHeight = ordinal,
                VerticalAlignment = ShapeParser.TextAnchor(placeholders.ResolveTextAnchor(shape)),
                AnchorsOverflow = true,
                Insets = WithinShape(shapeProperties, box, mirrored, new(
                    Inset(placeholders.ResolveBody(shape, _ => _.LeftInset?.Value), defaultSideInsetEmu),
                    Inset(placeholders.ResolveBody(shape, _ => _.TopInset?.Value), defaultEndInsetEmu),
                    Inset(placeholders.ResolveBody(shape, _ => _.RightInset?.Value), defaultSideInsetEmu),
                    Inset(placeholders.ResolveBody(shape, _ => _.BottomInset?.Value), defaultEndInsetEmu))),
                Columns = Math.Clamp(placeholders.ResolveBody(shape, _ => _.ColumnCount?.Value) ?? 1, 1, 16),
                ColumnSpacingPoints = (placeholders.ResolveBody(shape, _ => _.ColumnSpacing?.Value) ?? 0) / OoxmlUnits.EmusPerPoint
            };
        }

        // A shape with neither fill, outline nor text paints nothing — placeholders left empty by the
        // author are the bulk of these, and PowerPoint does not render their prompt text either.
        if (fill.IsNone &&
            line == null)
        {
            return null;
        }

        return new FloatingShapeElement
        {
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            FillColorHex = fill.ColorHex,
            FillAlpha = fill.Alpha,
            Gradient = fill.Gradient,
            Pattern = fill.Pattern,
            FillOutline = isWindow
                ? GradientPlacement.PageOutline(slideWidthPoints, slideHeightPoints, box.X, box.Y, box.Width, box.Height, box.RotationDegrees, box.FlipHorizontal, box.FlipVertical)
                : null,
            LineColorHex = line?.ColorHex,
            LineWidthPoints = line?.WidthPoints,
            LineDashPattern = line?.Dashes,
            RoundCap = line?.RoundCap ?? false,
            LineJoin = line?.Join ?? default,
            Preset = ResolvePreset(shapeProperties),
            Subpaths = ResolveSubpaths(shapeProperties, box.Width, box.Height),
            Layers = ShapeParser.Layers(shapeProperties, box.Width, box.Height),
            Softening = softening,
            RotationDegrees = box.RotationDegrees,
            FlipHorizontal = box.FlipHorizontal,
            FlipVertical = box.FlipVertical,
            RelativeHeight = ordinal
        };
    }

    SlideLine? ResolveLine(P.Shape shape, SlidePlaceholders placeholders)
    {
        var source = placeholders.ResolveOutlineSource(shape);
        if (ResolveOutline(source, shape.ShapeStyle) is not {ColorHex: { } color, WidthPoints: var width})
        {
            return null;
        }

        var declared = source?.GetFirstChild<A.Outline>();
        return new(
            color,
            width,
            LineDashReader.Read(declared),
            declared?.CapType?.Value == A.LineCapValues.Round,
            StrokeJoinReader.Read(source, shape.ShapeStyle, themeColors, placeholders.ResolveGeometrySource(shape)));
    }

    /// <summary>
    /// The paragraph style a title placeholder's text is given, so the exporters write it as the
    /// heading it is: a title slide's centred title (<c>ctrTitle</c>) is the deck's own title, an h1,
    /// and every other slide's title an h2 under it. Null for anything else, which stays a paragraph.
    /// </summary>
    static string? TitleStyle(P.PlaceholderShape? placeholder)
    {
        if (placeholder?.Type?.Value is not { } type)
        {
            return null;
        }

        return ((IEnumValue) type).Value switch
        {
            "ctrTitle" => "Title",
            "title" => "Heading2",
            _ => null
        };
    }

    /// <summary>
    /// Resolves a relationship on the part that owns it. An id that is perfectly valid on a slide means
    /// nothing on its layout or master — so a walk that spans all three has to treat a miss as "absent"
    /// instead of letting it abort the parse.
    /// </summary>
    static bool TryGetPart<T>(OpenXmlPart? host, string relationshipId, out T? part)
        where T : OpenXmlPart
    {
        if (host != null &&
            host.TryGetPartById(relationshipId, out var found) &&
            found is T typed)
        {
            part = typed;
            return true;
        }

        part = null;
        return false;
    }

    // A p:sp that is a straight line with an arrowhead at either end, and no text of its own.
    static bool IsDecoratedLine(P.Shape shape)
    {
        var preset = shape.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value;
        var outline = shape.ShapeProperties?.GetFirstChild<A.Outline>();
        return (preset == A.ShapeTypeValues.Line || preset == A.ShapeTypeValues.StraightConnector1) &&
               !HasVisibleText(shape.TextBody) &&
               (SlideLineEnd.Read(outline?.GetFirstChild<A.HeadEnd>(), 1) != null ||
                SlideLineEnd.Read(outline?.GetFirstChild<A.TailEnd>(), 1) != null);
    }

    /// <summary>
    /// A line or a connector, then the decoration at each end that has one: the line is stroked and a
    /// decoration is filled, so they are separate elements.
    /// </summary>
    IEnumerable<DocumentElement> ParseLine(P.ShapeProperties? shapeProperties, P.ShapeStyle? style, SlideTransform transform, uint ordinal)
    {
        var geometry = ResolveGeometry(shapeProperties?.Transform2D, transform);
        if (geometry is not { } box)
        {
            yield break;
        }

        var outline = ResolveOutline(shapeProperties, style);
        if (outline.ColorHex == null)
        {
            yield break;
        }

        // A straight connector runs corner to corner of its box, and a bent or curved one takes its preset's
        // path between them; the flips choose WHICH diagonal. The contour is emitted already mirrored rather
        // than leaving the flip flags set, so the result does not depend on how a painter chooses to apply
        // flips to a subpath.
        var drawn = ShapeParser.Layers(shapeProperties, box.Width, box.Height) is [{Open: true, Subpaths: [var bent]}]
            ? bent
            : [(0, 0), (1, 1)];
        List<(double X, double Y)> path =
        [
            .. drawn.Select(_ => (
                box.FlipHorizontal ? 1 - _.X : _.X,
                box.FlipVertical ? 1 - _.Y : _.Y))
        ];
        var start = path[0];
        var end = path[^1];

        var declared = shapeProperties?.GetFirstChild<A.Outline>();
        var lineWidth = outline.WidthPoints ?? 1;
        var head = SlideLineEnd.Read(declared?.GetFirstChild<A.HeadEnd>(), lineWidth);
        var tail = SlideLineEnd.Read(declared?.GetFirstChild<A.TailEnd>(), lineWidth);

        // Each end stops short under its decoration, the two meeting where the line is too short for both
        var headTrim = head?.Trim ?? 0;
        var tailTrim = tail?.Trim ?? 0;
        var length = path.Zip(path.Skip(1), (from, to) => Distance(from, to, box)).Sum();
        var shrink = Math.Max(1, (headTrim + tailTrim) / length);
        var afterStart = Beyond(path, headTrim / shrink, box);
        path.Reverse();
        var beforeEnd = Beyond(path, tailTrim / shrink, box);
        path.Reverse();
        CutBack(path, headTrim / shrink, box);
        path.Reverse();
        CutBack(path, tailTrim / shrink, box);
        path.Reverse();

        yield return new FloatingShapeElement
        {
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            LineColorHex = outline.ColorHex,
            LineWidthPoints = outline.WidthPoints,
            // A connector's a:prstDash and a:ln/@cap: offset's frame of dashed rules drew solid
            LineDashPattern = LineDashReader.Read(declared),
            RoundCap = declared?.CapType?.Value == A.LineCapValues.Round,
            LineJoin = StrokeJoinReader.Read(shapeProperties, style, themeColors),
            Subpaths = [path],
            OpenOutline = path.Count > 2,
            RotationDegrees = box.RotationDegrees,
            RelativeHeight = ordinal
        };

        if (head != null)
        {
            ordinal++;
            yield return Decoration(head, start, afterStart, box, outline.ColorHex, ordinal);
        }

        if (tail != null)
        {
            ordinal++;
            yield return Decoration(tail, end, beforeEnd, box, outline.ColorHex, ordinal);
        }
    }

    // The first point of a path farther along it than a length in points: what stands on its beginning, as
    // long as that, faces away from there.
    static (double X, double Y) Beyond(List<(double X, double Y)> path, double length, ResolvedBox box)
    {
        var point = 1;
        while (point < path.Count - 1 &&
               Distance(path[point - 1], path[point], box) is var piece &&
               piece <= length)
        {
            length -= piece;
            point++;
        }

        return path[point];
    }

    // Takes a length in points off the beginning of a path
    static void CutBack(List<(double X, double Y)> path, double length, ResolvedBox box)
    {
        while (path.Count > 2 &&
               Distance(path[0], path[1], box) is var piece &&
               piece <= length)
        {
            length -= piece;
            path.RemoveAt(0);
        }

        var last = Distance(path[0], path[1], box);
        if (length > 0 &&
            last > 0)
        {
            path[0] = Between(path[0], path[1], Math.Min(1, length / last));
        }
    }

    static double Distance((double X, double Y) from, (double X, double Y) to, ResolvedBox box) =>
        Math.Sqrt(Math.Pow((to.X - from.X) * box.Width, 2) + Math.Pow((to.Y - from.Y) * box.Height, 2));

    static (double X, double Y) Between((double X, double Y) from, (double X, double Y) to, double fraction) =>
        (from.X + (to.X - from.X) * fraction, from.Y + (to.Y - from.Y) * fraction);

    // A line end's outline set on the end point it decorates, facing away from the other one, with the
    // line's own rotation applied to its points.
    static FloatingShapeElement Decoration(SlideLineEnd lineEnd, (double X, double Y) at, (double X, double Y) other, ResolvedBox box, string colorHex, uint ordinal)
    {
        var radians = box.RotationDegrees * Math.PI / 180;
        var cos = Math.Cos(radians);
        var sin = Math.Sin(radians);
        var tip = OnSlide(at);
        var far = OnSlide(other);
        var length = Math.Sqrt((far.X - tip.X) * (far.X - tip.X) + (far.Y - tip.Y) * (far.Y - tip.Y));
        var backX = (far.X - tip.X) / length;
        var backY = (far.Y - tip.Y) / length;
        var points = lineEnd.Outline
            .Select(_ => (
                X: tip.X + backX * _.Back - backY * _.Across,
                Y: tip.Y + backY * _.Back + backX * _.Across))
            .ToList();
        var left = points.Min(_ => _.X);
        var top = points.Min(_ => _.Y);
        var width = points.Max(_ => _.X) - left;
        var height = points.Max(_ => _.Y) - top;

        return new()
        {
            WidthPoints = width,
            HeightPoints = height,
            HorizontalPositionPoints = left,
            VerticalPositionPoints = top,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            FillColorHex = colorHex,
            Subpaths = [points.Select(_ => ((_.X - left) / width, (_.Y - top) / height)).ToArray()],
            RelativeHeight = ordinal
        };

        (double X, double Y) OnSlide((double X, double Y) unit)
        {
            var x = (unit.X - 0.5) * box.Width;
            var y = (unit.Y - 0.5) * box.Height;
            return (
                box.X + box.Width / 2 + x * cos - y * sin,
                box.Y + box.Height / 2 + x * sin + y * cos);
        }
    }

    /// <summary>
    /// The fill under a picture, which shows where the picture is transparent: its own <c>spPr</c>
    /// fill, or else that of the placeholder it fills. fashion-infographics-poster's logo is a PNG
    /// clear around its lettering in a layout picture placeholder filled <c>bg1</c>, and PowerPoint
    /// sets it on that black box, where it stood on the slide's grey.
    /// </summary>
    FloatingShapeElement? PictureFill(P.Picture picture, SlidePlaceholders placeholders, FloatingImageElement image, uint ordinal)
    {
        // A JPEG has no transparency for a fill to show through, and drawn under it the fill only
        // fringed its antialiased edges (lines' and dappled's photos)
        var placeholder = picture.NonVisualPictureProperties?.ApplicationNonVisualDrawingProperties?.GetFirstChild<P.PlaceholderShape>();
        if (image.ContentType is "image/jpeg" or "image/jpg" ||
            placeholders.ResolvePictureFillSource(picture, placeholder) is not { } source)
        {
            return null;
        }

        var fill = ResolveFill(source, null);
        if (fill.IsNone)
        {
            return null;
        }

        // Drawn a pixel inside the picture's box, so that its antialiased edge stays under the picture:
        // lines' opaque PNG photos stand in placeholders filled teal, which fringed their edges
        const double inset = 0.75;
        if (image.WidthPoints <= 2 * inset ||
            image.HeightPoints <= 2 * inset)
        {
            return null;
        }

        return new()
        {
            WidthPoints = image.WidthPoints - 2 * inset,
            HeightPoints = image.HeightPoints - 2 * inset,
            HorizontalPositionPoints = image.HorizontalPositionPoints + inset,
            VerticalPositionPoints = image.VerticalPositionPoints + inset,
            HorizontalAnchor = image.HorizontalAnchor,
            VerticalAnchor = image.VerticalAnchor,
            FillColorHex = fill.ColorHex,
            FillAlpha = fill.Alpha,
            Gradient = fill.Gradient,
            Pattern = fill.Pattern,
            Preset = image.ClipToEllipse ? PresetShape.Ellipse : PresetShape.Rect,
            Subpaths = image.ClipSubpaths,
            RotationDegrees = image.RotationDegrees,
            RelativeHeight = ordinal
        };
    }

    DocumentElement? ParsePicture(P.Picture picture, SlideTransform transform, OpenXmlPart? hostPart, SlidePlaceholders placeholders, uint ordinal)
    {
        var placeholder = picture.NonVisualPictureProperties?
            .ApplicationNonVisualDrawingProperties?
            .GetFirstChild<P.PlaceholderShape>();
        var geometry = ResolveGeometry(
            placeholders.ResolveTransform(picture.ShapeProperties?.Transform2D, placeholder),
            transform);
        if (geometry is not { } box)
        {
            return null;
        }

        if (picture.BlipFill == null || hostPart == null)
        {
            return null;
        }

        var (data, contentType, rasterFallback, rasterFallbackContentType) = ShapeParser.ExtractPicture(picture.BlipFill, hostPart, partBytes);
        if (data is not {Length: > 0})
        {
            return null;
        }

        var blip = picture.BlipFill.Blip;
        var (clipToEllipse, clipSubpaths, clipLayers) = BlipReader.ReadPictureClip(PictureGeometry(picture, placeholder, placeholders), box.Width, box.Height);

        return new FloatingImageElement
        {
            ImageData = data,
            ContentType = contentType,
            RasterFallbackData = rasterFallback,
            RasterFallbackContentType = rasterFallbackContentType,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            WrapType = WrapType.None,
            RotationDegrees = box.RotationDegrees,
            FlipHorizontal = box.FlipHorizontal,
            FlipVertical = box.FlipVertical,
            Crop = BlipReader.OverOutline(ReadCrop(picture.BlipFill), clipSubpaths),
            Outline = PictureOutline(picture, placeholder, placeholders),
            ClipToEllipse = clipToEllipse,
            ClipSubpaths = clipSubpaths,
            ClipLayers = clipLayers,
            Recolor = BlipReader.ReadRecolor(blip, themeColors),
            Opacity = BlipReader.ReadBlipOpacity(blip),
            Softening = BlipReader.ReadSoftening(picture.ShapeProperties),
            Description = picture.NonVisualPictureProperties?
                .NonVisualDrawingProperties?.Description?.Value,
            RelativeHeight = ordinal
        };
    }

    /// <summary>
    /// The picture under a shape's outline and text, cut to the shape: its own picture fill, or the part
    /// of the slide's background picture it stands on for one that says <c>useBgFill</c>. sketchlines'
    /// agenda layout fills three blobs with photos (two duotoned), which drew in the style's accent red.
    /// </summary>
    DocumentElement? ShapePicture(P.Shape shape, SlideTransform transform, SlidePlaceholders placeholders, OpenXmlPart? hostPart, uint ordinal)
    {
        var useBackground = shape.UseBackgroundFill?.Value == true;
        var background = useBackground ? slideBackground as FloatingImageElement : null;
        var fill = useBackground ? null : shape.ShapeProperties?.GetFirstChild<A.BlipFill>();
        if ((background == null && fill == null) ||
            ResolveGeometry(placeholders.ResolveTransform(shape), transform) is not { } box)
        {
            return null;
        }

        var geometrySource = placeholders.ResolveGeometrySource(shape);
        if (fill != null)
        {
            // Its line is ParseShape's, but for one softened with the picture
            var softening = BlipReader.ReadSoftening(placeholders.ResolveEffectSource(shape));
            var line = softening == null ? null : ResolveLine(shape, placeholders);
            return PictureFilled(fill, geometrySource, hostPart, box, ordinal, softening, line);
        }

        // The background shows through in place, so a turned shape would need it turned back: left out.
        if (background == null ||
            box.RotationDegrees != 0)
        {
            return null;
        }

        var (clipToEllipse, clipSubpaths, clipLayers) = BlipReader.ReadPictureClip(geometrySource, box.Width, box.Height);
        var crop = background.Crop ?? new();
        var across = 1 - crop.Left - crop.Right;
        var down = 1 - crop.Top - crop.Bottom;
        return new FloatingImageElement
        {
            ImageData = background.ImageData,
            ContentType = background.ContentType,
            RasterFallbackData = background.RasterFallbackData,
            RasterFallbackContentType = background.RasterFallbackContentType,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            WrapType = WrapType.None,
            Crop = new()
            {
                Left = crop.Left + across * box.X / slideWidthPoints,
                Right = crop.Right + across * (1 - (box.X + box.Width) / slideWidthPoints),
                Top = crop.Top + down * box.Y / slideHeightPoints,
                Bottom = crop.Bottom + down * (1 - (box.Y + box.Height) / slideHeightPoints)
            },
            ClipToEllipse = clipToEllipse,
            ClipSubpaths = clipSubpaths,
            ClipLayers = clipLayers,
            Recolor = background.Recolor,
            Opacity = background.Opacity,
            RelativeHeight = ordinal
        };
    }

    /// <summary>
    /// A picture fill over a box, clipped to the geometry it fills: stretched over it (<c>a:stretch</c>)
    /// or repeated at the picture's own size (<c>a:tile</c>). A shape's soft edges are of its line as well, so
    /// one with them hands its line in with them, and is a shape with both.
    /// </summary>
    DocumentElement? PictureFilled(A.BlipFill fill, OpenXmlElement? geometrySource, OpenXmlPart? hostPart, ResolvedBox box, uint ordinal, ImageSoftening? softening = null, SlideLine? line = null)
    {
        if (hostPart == null)
        {
            return null;
        }

        var (data, contentType, rasterFallback, rasterFallbackContentType) = ShapeParser.ExtractPicture(fill, hostPart, partBytes);
        if (data is not {Length: > 0})
        {
            return null;
        }

        var tile = BlipReader.ReadTile(fill, data);
        if (tile != null ||
            line != null)
        {
            var subpaths = ResolveSubpaths(geometrySource, box.Width, box.Height);
            return new FloatingShapeElement
            {
                // A shape draws no SVG, only the picture saved beside it
                ImageData = rasterFallback ?? data,
                ImageContentType = rasterFallback == null ? contentType : rasterFallbackContentType,
                ImageTile = tile == null ? null : BlipReader.OverOutline(tile, subpaths, box.Width, box.Height),
                ImageCrop = tile == null ? BlipReader.OverOutline(BlipReader.ReadCrop(fill), subpaths) : null,
                ImageOpacity = BlipReader.ReadBlipOpacity(fill.Blip),
                ImageRecolor = BlipReader.ReadRecolor(fill.Blip, themeColors),
                WidthPoints = box.Width,
                HeightPoints = box.Height,
                HorizontalPositionPoints = box.X,
                VerticalPositionPoints = box.Y,
                HorizontalAnchor = HorizontalAnchor.Page,
                VerticalAnchor = VerticalAnchor.Paragraph,
                Preset = ResolvePreset(geometrySource),
                Subpaths = subpaths,
                Layers = ShapeParser.Layers(geometrySource, box.Width, box.Height),
                LineColorHex = line?.ColorHex,
                LineWidthPoints = line?.WidthPoints,
                LineDashPattern = line?.Dashes,
                RoundCap = line?.RoundCap ?? false,
                LineJoin = line?.Join ?? default,
                Softening = softening,
                RotationDegrees = box.RotationDegrees,
                FlipHorizontal = box.FlipHorizontal,
                FlipVertical = box.FlipVertical,
                RelativeHeight = ordinal
            };
        }

        var (clipToEllipse, clipSubpaths, clipLayers) = BlipReader.ReadPictureClip(geometrySource, box.Width, box.Height);
        return new FloatingImageElement
        {
            ImageData = data,
            ContentType = contentType,
            RasterFallbackData = rasterFallback,
            RasterFallbackContentType = rasterFallbackContentType,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            WrapType = WrapType.None,
            RotationDegrees = box.RotationDegrees,
            FlipHorizontal = box.FlipHorizontal,
            FlipVertical = box.FlipVertical,
            Crop = BlipReader.OverOutline(BlipReader.ReadCrop(fill), clipSubpaths),
            ClipToEllipse = clipToEllipse,
            ClipSubpaths = clipSubpaths,
            ClipLayers = clipLayers,
            Recolor = BlipReader.ReadRecolor(fill.Blip, themeColors),
            Opacity = BlipReader.ReadBlipOpacity(fill.Blip),
            Softening = softening,
            RelativeHeight = ordinal
        };
    }

    /// <summary>
    /// The <c>p:spPr</c> whose geometry crops a picture: its own when it declares one, otherwise the
    /// first up its placeholder chain that does. A picture dropped into a layout's picture slot
    /// carries only an <c>a:xfrm</c> and takes the slot's shape — Basic.pptx's Q&amp;A layout cuts
    /// an arc out of its photo slot for the decoration behind it, and the photo drawn as a full
    /// rectangle hid that decoration.
    /// </summary>
    static OpenXmlElement? PictureGeometry(P.Picture picture, P.PlaceholderShape? placeholder, SlidePlaceholders placeholders)
    {
        if (HasGeometry(picture.ShapeProperties))
        {
            return picture.ShapeProperties;
        }

        foreach (var inherited in placeholders.Matches(placeholder))
        {
            if (HasGeometry(inherited.ShapeProperties))
            {
                return inherited.ShapeProperties;
            }
        }

        return picture.ShapeProperties;

        static bool HasGeometry(OpenXmlElement? properties) =>
            properties?.GetFirstChild<A.PresetGeometry>() != null ||
            properties?.GetFirstChild<A.CustomGeometry>() != null;
    }

    /// <summary>
    /// The DrawingML namespace SmartArt's pre-laid-out fallback lives in. Its shapes are read through
    /// <see cref="OpenXmlElement"/> rather than generated types because the payload is entirely
    /// standard DrawingML — <c>a:xfrm</c>, <c>a:prstGeom</c>, <c>a:solidFill</c> — wrapped in
    /// <c>dsp:</c> elements.
    /// </summary>
    const string diagramDrawingNamespace = "http://schemas.microsoft.com/office/drawing/2008/diagram";

    /// <summary>
    /// A <c>p:graphicFrame</c> holds a table, a chart or SmartArt, distinguished by the
    /// <c>a:graphicData/@uri</c>.
    ///
    /// SmartArt is the interesting case, and it renders properly here: every deck ships a
    /// <c>diagramDrawing</c> part holding the diagram ALREADY laid out as ordinary absolutely
    /// positioned DrawingML shapes, so no diagram engine is needed. (This differs from the DOCX
    /// corpus, where no such fallback ships and SmartArt only reserves space — see
    /// docs/word-features.md.)
    /// </summary>
    IEnumerable<DocumentElement> ParseGraphicFrame(P.GraphicFrame frame, SlideTransform transform, OpenXmlPart? hostPart, uint ordinal)
    {
        var graphicData = frame.Graphic?.GraphicData;
        var uri = graphicData?.Uri?.Value;

        if (uri == "http://schemas.openxmlformats.org/drawingml/2006/table")
        {
            if (ParseTable(frame, graphicData!, transform, hostPart, ordinal) is { } table)
            {
                yield return table;
            }

            yield break;
        }

        if (uri == "http://schemas.openxmlformats.org/drawingml/2006/chart")
        {
            if (ParseChart(frame, graphicData!, transform, hostPart, ordinal) is { } chart)
            {
                yield return chart;
            }

            yield break;
        }

        if (uri == "http://schemas.openxmlformats.org/presentationml/2006/ole")
        {
            foreach (var element in ParseOle(frame, graphicData!, transform, hostPart, ordinal))
            {
                yield return element;
            }

            yield break;
        }

        if (uri != "http://schemas.openxmlformats.org/drawingml/2006/diagram")
        {
            yield break;
        }

        var drawing = ResolveDiagramDrawing(graphicData!, hostPart);
        if (drawing == null)
        {
            yield break;
        }

        // dsp shapes are authored relative to the frame's origin, so the frame contributes a pure
        // translation on top of whatever group transform is already in force.
        var offsetX = frame.Transform?.Offset?.X?.Value ?? 0;
        var offsetY = frame.Transform?.Offset?.Y?.Value ?? 0;
        var (frameX, frameY, _, _) = transform.Apply(offsetX, offsetY, 0, 0);
        var frameTransform = transform with
        {
            OffsetX = frameX,
            OffsetY = frameY
        };

        var index = ordinal;
        foreach (var shape in drawing.Descendants()
                     .Where(_ => _ is {LocalName: "sp", NamespaceUri: diagramDrawingNamespace}))
        {
            if (ParseDiagramShape(shape, frameTransform, index) is { } parsed)
            {
                yield return parsed;
                index++;
            }
        }
    }

    /// <summary>
    /// A table frame, wrapped in a text box rather than emitted as a floating table.
    ///
    /// The wrapper is what gives a slide table absolute placement. The fragmenter's floating-table
    /// path offers two anchors and neither fits: a text anchor advances the flow cursor, which would
    /// shift every shape emitted after it, while a page anchor defers the rows to the pending-float
    /// queue that a slide never drains. A text box places its content at absolute coordinates,
    /// touches no flow state, and lays out a nested table through the ordinary cell-content path.
    /// </summary>
    /// <summary>
    /// A chart frame's <c>c:chart/@r:id</c> names a chart part on the slide, read by the same
    /// <see cref="ChartReader"/> as Word's and Excel's charts and composed at layout. A chart type the
    /// reader does not draw yields nothing, leaving the slot blank rather than drawing a wrong chart.
    /// </summary>
    DocumentElement? ParseChart(P.GraphicFrame frame, A.GraphicData graphicData, SlideTransform transform, OpenXmlPart? hostPart, uint ordinal)
    {
        var reference = graphicData.Elements().FirstOrDefault(_ => _.LocalName == "chart");
        var relationshipId = reference?.GetAttributes().FirstOrDefault(_ => _.LocalName == "id").Value;
        if (hostPart == null ||
            string.IsNullOrEmpty(relationshipId) ||
            !hostPart.TryGetPartById(relationshipId, out var part) ||
            ResolveGeometry(frame.Transform, transform) is not { } box ||
            chartReader.Read(ChartReader.Root(part)) is not { } chart)
        {
            return null;
        }

        return new FloatingChartElement
        {
            Chart = chart,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            RelativeHeight = ordinal
        };
    }

    /// <summary>
    /// An embedded OLE object (<c>p:oleObj</c>) is drawn from the preview picture it stores: the server
    /// that made it — MS Graph, for an old chart — is not here to draw it again, which is what PowerPoint
    /// does too. The preview is the <c>p:pic</c> the object carries (inside <c>mc:Fallback</c> where the
    /// file has an <c>mc:AlternateContent</c>) or, in an older file, the <c>v:imagedata</c> of the VML
    /// shape its <c>spid</c> names. It is stretched over the frame. A metafile (EMF, WMF) is played into
    /// shapes and text (<see cref="MetafileReader"/>, <see cref="MetafileElements"/>); any other picture
    /// is placed as one. An object with no preview, or one that cannot be read, leaves the slot blank.
    /// </summary>
    IEnumerable<DocumentElement> ParseOle(P.GraphicFrame frame, A.GraphicData graphicData, SlideTransform transform, OpenXmlPart? hostPart, uint ordinal)
    {
        if (hostPart == null ||
            ResolveGeometry(frame.Transform, transform) is not { } box ||
            OlePreview(graphicData, hostPart) is not { } preview)
        {
            yield break;
        }

        var (data, contentType) = preview;
        if (MetafileDrawing.IsMetafile(contentType))
        {
            if (MetafileDrawing.For(data, contentType) is not { } drawing)
            {
                yield break;
            }

            foreach (var (clip, part) in drawing.Parts())
            {
                if (clip == null)
                {
                    foreach (var element in MetafileElements.For(part, box.X, box.Y, box.Width, box.Height, ordinal))
                    {
                        yield return element;
                    }
                }
                else if (MetafileSvg.Write(part, box.Width, box.Height) is { } svg)
                {
                    // No shape or text box is cut to an outline of another's, so what the metafile clips is a
                    // picture of its own.
                    yield return new FloatingImageElement
                    {
                        ImageData = Encoding.UTF8.GetBytes(svg),
                        ContentType = SvgDrawing.ContentType,
                        Metafile = part,
                        WidthPoints = box.Width,
                        HeightPoints = box.Height,
                        HorizontalPositionPoints = box.X,
                        VerticalPositionPoints = box.Y,
                        HorizontalAnchor = HorizontalAnchor.Page,
                        VerticalAnchor = VerticalAnchor.Paragraph,
                        WrapType = WrapType.None,
                        RelativeHeight = ordinal
                    };
                }
            }

            yield break;
        }

        yield return new FloatingImageElement
        {
            ImageData = data,
            ContentType = contentType,
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            WrapType = WrapType.None,
            RelativeHeight = ordinal
        };
    }

    // The bytes and type of an OLE object's preview picture: its p:pic's blip, else the image of the VML
    // shape its spid names.
    (byte[] Data, string ContentType)? OlePreview(A.GraphicData graphicData, OpenXmlPart hostPart)
    {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var blip = graphicData.Descendants().FirstOrDefault(_ => _.LocalName == "blip");
        var embed = blip?.GetAttributes().FirstOrDefault(_ => _ is {LocalName: "embed", NamespaceUri: relationships}).Value;
        if (!string.IsNullOrEmpty(embed) &&
            Image(hostPart, embed) is { } picture)
        {
            return picture;
        }

        var spid = graphicData.Descendants()
            .Where(_ => _.LocalName == "oleObj")
            .Select(_ => _.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == "spid").Value)
            .FirstOrDefault(_ => !string.IsNullOrEmpty(_));
        if (spid == null)
        {
            return null;
        }

        foreach (var vml in hostPart.Parts.Select(_ => _.OpenXmlPart).OfType<VmlDrawingPart>())
        {
            using var stream = vml.GetStream(FileMode.Open, FileAccess.Read);
            var document = XDocument.Load(stream);
            var shape = document.Descendants()
                .FirstOrDefault(_ => _.Name.LocalName == "shape" &&
                                     _.Attributes().Any(attribute => attribute.Name.LocalName is "spid" or "id" && attribute.Value == spid));
            var relationship = shape?.Descendants()
                .Where(_ => _.Name.LocalName == "imagedata")
                .SelectMany(_ => _.Attributes())
                .FirstOrDefault(_ => _.Name.LocalName is "relid" or "id")?.Value;
            if (relationship != null &&
                Image(vml, relationship) is { } image)
            {
                return image;
            }
        }

        return null;

        (byte[] Data, string ContentType)? Image(OpenXmlPart owner, string id)
        {
            if (!owner.TryGetPartById(id, out var part))
            {
                return null;
            }

            var bytes = partBytes(part);
            if (bytes.Length == 0)
            {
                return null;
            }

            return (bytes, part.ContentType);
        }
    }

    DocumentElement? ParseTable(P.GraphicFrame frame, A.GraphicData graphicData, SlideTransform transform, OpenXmlPart? hostPart, uint ordinal)
    {
        var table = graphicData.GetFirstChild<A.Table>();
        if (table == null)
        {
            return null;
        }

        var geometry = ResolveGeometry(frame.Transform, transform);
        if (geometry is not { } box)
        {
            return null;
        }

        var style = TableStyleResolver.For(table, tableStylesPart, themeColors, fillStyles);
        var parsed = new SlideTableParser(themeColors, textParser, style, hostPart, partBytes).Parse(table);
        if (parsed == null)
        {
            return null;
        }

        return new FloatingTextBoxElement
        {
            Content = [parsed],
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            RelativeHeight = ordinal
        };
    }

    /// <summary>
    /// Walks graphicFrame → <c>dgm:relIds/@r:dm</c> → the diagram data part → its
    /// <c>dsp:dataModelExt/@relId</c> → the drawing part. The drawing relationship hangs off the
    /// SLIDE, not off the data part, which is why the data part has to be read to find it.
    /// </summary>
    static OpenXmlElement? ResolveDiagramDrawing(A.GraphicData graphicData, OpenXmlPart? hostPart)
    {
        var relationshipIds = graphicData.ChildElements.FirstOrDefault(_ => _.LocalName == "relIds");
        var dataId = relationshipIds?.GetAttributes()
            .FirstOrDefault(_ => _.LocalName == "dm").Value;
        if (dataId == null || hostPart == null || !TryGetPart(hostPart, dataId, out DiagramDataPart? dataPart))
        {
            return null;
        }

        var drawingId = dataPart!.DataModelRoot?.Descendants()
            .FirstOrDefault(_ => _ is {LocalName: "dataModelExt", NamespaceUri: diagramDrawingNamespace})?
            .GetAttributes()
            .FirstOrDefault(_ => _.LocalName == "relId").Value;
        if (drawingId == null || !TryGetPart(hostPart, drawingId, out DiagramPersistLayoutPart? drawingPart))
        {
            return null;
        }

        return drawingPart!.RootElement;
    }

    DocumentElement? ParseDiagramShape(OpenXmlElement shape, SlideTransform transform, uint ordinal)
    {
        var shapeProperties = shape.ChildElements.FirstOrDefault(_ => _.LocalName == "spPr");
        var geometry = ResolveGeometry(shapeProperties?.GetFirstChild<A.Transform2D>(), transform);
        if (geometry is not { } box)
        {
            return null;
        }

        var textBody = shape.ChildElements.FirstOrDefault(_ => _.LocalName == "txBody");
        var style = shape.ChildElements.FirstOrDefault(_ => _.LocalName == "style");
        var fill = ResolveFill(shapeProperties, style).In(shapeProperties);
        var outline = ResolveOutline(shapeProperties, style);

        if (HasVisibleText(textBody))
        {
            // A diagram node's text carries its own a:pPr/a:rPr in full, so the cascade is empty.
            var (mirrored, rotation) = TextBoxTurn(box);
            return new FloatingTextBoxElement
            {
                Content = textParser.Parse(textBody!, new([])),
                WidthPoints = box.Width,
                HeightPoints = box.Height,
                HorizontalPositionPoints = box.X,
                VerticalPositionPoints = box.Y,
                HorizontalAnchor = HorizontalAnchor.Page,
                VerticalAnchor = VerticalAnchor.Paragraph,
                BackgroundColorHex = fill.ColorHex,
                BackgroundAlpha = fill.Alpha,
                Gradient = mirrored ? fill.Gradient?.Mirrored() : fill.Gradient,
                Pattern = fill.Pattern,
                LineColorHex = outline.ColorHex,
                LineWidthPoints = outline.WidthPoints ?? 0,
                LineJoin = StrokeJoinReader.Read(shapeProperties, style, themeColors),
                Subpaths = Mirror(ShapeParser.TextBoxOutline(shapeProperties, box.Width, box.Height), mirrored),
                Layers = ShapeParser.Layers(shapeProperties, box.Width, box.Height)?
                    .Select(_ => _ with
                    {
                        Subpaths = Mirror(_.Subpaths, mirrored)
                    })
                    .ToList(),
                Softening = BlipReader.ReadSoftening(shapeProperties),
                RotationDegrees = rotation,
                RelativeHeight = ordinal,
                VerticalAlignment = ShapeParser.TextAnchor(textBody?.GetFirstChild<A.BodyProperties>()?.Anchor?.Value),
                AnchorsOverflow = true,
                Insets = WithinShape(shapeProperties, box, mirrored, new(
                    Inset(textBody?.GetFirstChild<A.BodyProperties>()?.LeftInset?.Value, defaultSideInsetEmu),
                    Inset(textBody?.GetFirstChild<A.BodyProperties>()?.TopInset?.Value, defaultEndInsetEmu),
                    Inset(textBody?.GetFirstChild<A.BodyProperties>()?.RightInset?.Value, defaultSideInsetEmu),
                    Inset(textBody?.GetFirstChild<A.BodyProperties>()?.BottomInset?.Value, defaultEndInsetEmu)))
            };
        }

        if (fill.IsNone &&
            outline.ColorHex == null)
        {
            return null;
        }

        return new FloatingShapeElement
        {
            WidthPoints = box.Width,
            HeightPoints = box.Height,
            HorizontalPositionPoints = box.X,
            VerticalPositionPoints = box.Y,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Paragraph,
            FillColorHex = fill.ColorHex,
            FillAlpha = fill.Alpha,
            Gradient = fill.Gradient,
            Pattern = fill.Pattern,
            LineColorHex = outline.ColorHex,
            LineWidthPoints = outline.WidthPoints,
            LineJoin = StrokeJoinReader.Read(shapeProperties, style, themeColors),
            Preset = ResolvePreset(shapeProperties),
            Subpaths = ResolveSubpaths(shapeProperties, box.Width, box.Height),
            Layers = ShapeParser.Layers(shapeProperties, box.Width, box.Height),
            Softening = BlipReader.ReadSoftening(shapeProperties),
            RotationDegrees = box.RotationDegrees,
            FlipHorizontal = box.FlipHorizontal,
            FlipVertical = box.FlipVertical,
            RelativeHeight = ordinal
        };
    }

    /// <summary>
    /// Maps a shape's <c>a:xfrm</c> through the accumulated group transform into slide points.
    /// Null when nothing in the placeholder chain declared geometry, or the shape is degenerate.
    /// </summary>
    internal static ResolvedBox? ResolveGeometry(OpenXmlElement? shapeTransform, SlideTransform transform)
    {
        if (shapeTransform == null)
        {
            return null;
        }

        // Read generically rather than off A.Transform2D: a shape's a:xfrm, a graphic frame's
        // p:xfrm and a diagram shape's dsp a:xfrm are three different generated types wrapping the
        // identical a:off / a:ext / rot / flip payload.
        var offset = shapeTransform.GetFirstChild<A.Offset>();
        var extents = shapeTransform.GetFirstChild<A.Extents>();
        var attributes = shapeTransform.GetAttributes();

        var offsetX = offset?.X?.Value ?? 0;
        var offsetY = offset?.Y?.Value ?? 0;
        var extentX = extents?.Cx?.Value ?? 0;
        var extentY = extents?.Cy?.Value ?? 0;

        // Zero on ONE axis is legitimate and common: a horizontal rule is a connector with cy="0",
        // a vertical one has cx="0". Rejecting those (as an area test would) drops every divider a
        // template draws. Only a negative extent, or a shape with no extent at all, is degenerate.
        if (extentX < 0 || extentY < 0 || (extentX == 0 &&
                                           extentY == 0))
        {
            return null;
        }

        var (x, y, width, height) = transform.Apply(offsetX, offsetY, extentX, extentY);

        // rot is 60000ths of a degree, clockwise.
        var rotationDegrees = (long.TryParse(Attribute(attributes, "rot"), out var rotation) ? rotation : 0) / 60000.0;
        var flipHorizontal = Attribute(attributes, "flipH") is "1" or "true";
        var flipVertical = Attribute(attributes, "flipV") is "1" or "true";

        // A mirroring group flips the shape itself on that axis, and a mirror turns a clockwise
        // rotation anticlockwise: M·R(θ) = R(−θ)·M. Mirrored on both axes the two negations cancel.
        if (!transform.IsAxisAligned)
        {
            // Under a rotated group the map is R(θ)·S, or R(θ)·diag(s, −s) when mirrored: the shape
            // turns by the group's θ as well as its own, and a mirror flips it top to bottom and
            // turns its own rotation the other way.
            if (transform.Mirrors)
            {
                flipVertical = !flipVertical;
                rotationDegrees = -rotationDegrees;
            }

            rotationDegrees = (rotationDegrees + transform.RotationDegrees) % 360;
        }
        else
        {
            if (transform.MirrorsX)
            {
                flipHorizontal = !flipHorizontal;
                rotationDegrees = -rotationDegrees;
            }

            if (transform.MirrorsY)
            {
                flipVertical = !flipVertical;
                rotationDegrees = -rotationDegrees;
            }
        }

        if (rotationDegrees < 0)
        {
            rotationDegrees += 360;
        }

        return new(
            x / OoxmlUnits.EmusPerPoint,
            y / OoxmlUnits.EmusPerPoint,
            width / OoxmlUnits.EmusPerPoint,
            height / OoxmlUnits.EmusPerPoint,
            rotationDegrees,
            flipHorizontal,
            flipVertical);
    }

    static string? Attribute(IEnumerable<OpenXmlAttribute> attributes, string name)
    {
        foreach (var attribute in attributes)
        {
            if (attribute.LocalName == name)
            {
                return attribute.Value;
            }
        }

        return null;
    }

    internal readonly record struct ResolvedBox(
        double X,
        double Y,
        double Width,
        double Height,
        double RotationDegrees,
        bool FlipHorizontal,
        bool FlipVertical);

    // The fill of the group being walked, for members that say a:grpFill
    OpenXmlElement? groupFillSource;

    /// <summary>
    /// The shape's fill: a direct <c>a:solidFill</c>/<c>a:gradFill</c>/<c>a:pattFill</c> first, then the
    /// <c>p:style/a:fillRef</c> theme reference. The reference matters — template shapes routinely
    /// carry no direct fill at all and take their entire colour from it.
    /// </summary>
    ShapeFill ResolveFill(OpenXmlElement? properties, OpenXmlElement? style)
    {
        // A member filled as its group is takes the group's fill: funky-shapes-dark's wave and dot
        // grid are white members of groups filled tx1, and drew nothing. The group's own properties
        // are read in the member's place, and never say a:grpFill themselves: a group is only made
        // the source when it has a fill of its own.
        if (properties?.GetFirstChild<A.GroupFill>() != null)
        {
            if (groupFillSource is not { } group)
            {
                return ShapeFill.None;
            }

            properties = group;
            style = null;
        }

        if (properties?.GetFirstChild<A.NoFill>() != null)
        {
            return ShapeFill.None;
        }

        if (properties?.GetFirstChild<A.SolidFill>() is { } solid)
        {
            return new(ShapeParser.ExtractSolidFillColor(solid, themeColors), ShapeParser.ExtractSolidFillAlpha(solid));
        }

        if (properties?.GetFirstChild<A.GradientFill>() is { } gradient)
        {
            return new(null, Gradient: ShapeParser.ExtractGradientFill(gradient, themeColors));
        }

        if (properties?.GetFirstChild<A.PatternFill>() is { } pattern)
        {
            return new(null, Pattern: ShapeParser.ExtractPatternFill(pattern, themeColors));
        }

        if (style?.GetFirstChild<A.FillReference>() is { } fillReference)
        {
            return fillStyles.Resolve(fillReference, fillReference.Index?.Value);
        }

        return ShapeFill.None;
    }

    // The line round a picture, its own or its slot's. It lies wholly outside the picture, as Word's does
    // (PowerPoint 16, lines of 6, 12 and 20pt, 2026-12-24).
    ImageOutline? PictureOutline(P.Picture picture, P.PlaceholderShape? placeholder, SlidePlaceholders placeholders)
    {
        var properties = placeholders.Matches(placeholder)
            .Select(OpenXmlElement? (_) => _.ShapeProperties)
            .Prepend(picture.ShapeProperties)
            .FirstOrDefault(_ => _?.GetFirstChild<A.Outline>() != null);
        if (ResolveOutline(properties, picture.ShapeStyle) is not ({ } color, { } width and > 0))
        {
            return null;
        }

        var solid = properties?.GetFirstChild<A.Outline>()?.GetFirstChild<A.SolidFill>();
        return new(
            width,
            color,
            solid == null ? 1 : ShapeParser.ExtractSolidFillAlpha(solid),
            Join: StrokeJoinReader.Read(properties, picture.ShapeStyle, themeColors, picture.ShapeProperties),
            Dashes: LineDashReader.Read(properties?.GetFirstChild<A.Outline>()),
            RoundCap: properties?.GetFirstChild<A.Outline>()?.CapType?.Value == A.LineCapValues.Round);
    }

    // DrawingML's line width where nothing states one, which PowerPoint draws too (4px at 384 dpi).
    const double defaultLineWidthPoints = 0.75;

    (string? ColorHex, double? WidthPoints) ResolveOutline(OpenXmlElement? properties, OpenXmlElement? style)
    {
        var outline = properties?.GetFirstChild<A.Outline>();
        if (outline?.GetFirstChild<A.NoFill>() != null)
        {
            return (null, null);
        }

        // Index 0 is "no line", as a fill reference's is "no fill", and the rest are the theme's
        // line styles, whose width stands in for one the shape does not state itself.
        var reference = style?.GetFirstChild<A.LineReference>();
        var index = (int) (reference?.Index?.Value ?? 0);
        var widths = (themeColors ?? new()).LineStyleWidthsEmu;
        var width = outline?.Width?.Value is { } emu
            ? emu / OoxmlUnits.EmusPerPoint
            : index > 0 && index < widths.Count
                ? widths[index] / OoxmlUnits.EmusPerPoint
                : defaultLineWidthPoints;

        if (outline?.GetFirstChild<A.SolidFill>() is { } solid)
        {
            return (ShapeParser.ExtractSolidFillColor(solid, themeColors), width);
        }

        if (reference != null &&
            index > 0 &&
            ShapeParser.ExtractSolidFillColor(reference, themeColors) is { } referenced)
        {
            return (referenced, width);
        }

        return (null, null);
    }

    static PresetShape ResolvePreset(OpenXmlElement? properties)
    {
        if (properties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == A.ShapeTypeValues.Ellipse)
        {
            return PresetShape.Ellipse;
        }

        return PresetShape.Rect;
    }

    // DrawingML's text insets when a:bodyPr declares none: 0.1in at the sides, 0.05in top and bottom.
    const int defaultSideInsetEmu = 91440;
    const int defaultEndInsetEmu = 45720;

    /// <summary>
    /// A text inset in points. Without them a slide's text stood on its box's edge, 7.2pt left of
    /// where PowerPoint sets it (pebble's agenda at x=640px for PowerPoint's 650 at 96 dpi).
    /// </summary>
    static double Inset(int? declaredEmu, int defaultEmu) =>
        (declaredEmu ?? defaultEmu) / OoxmlUnits.EmusPerPoint;

    /// <summary>
    /// The insets of a shape's text from its box: the body's own, taken from the text rectangle of the shape's
    /// geometry, which is mirrored with the shape.
    /// </summary>
    static WordArtInsets WithinShape(OpenXmlElement? shapeProperties, ResolvedBox box, bool mirrored, WordArtInsets insets)
    {
        var rectangle = ShapeParser.TextInsets(shapeProperties, box.Width, box.Height);
        return insets + (mirrored ? new(rectangle.Right, rectangle.Top, rectangle.Left, rectangle.Bottom) : rectangle);
    }


    /// <summary>
    /// How a flipped shape that holds text is drawn: PowerPoint mirrors the shape and never the text, but one
    /// flipped upside down it turns over with its text (probed 2026-12-24), which leaves the shape mirrored
    /// left to right.
    /// </summary>
    static (bool Mirrored, double Rotation) TextBoxTurn(ResolvedBox box) =>
        box.FlipVertical
            ? (!box.FlipHorizontal, (box.RotationDegrees + 180) % 360)
            : (box.FlipHorizontal, box.RotationDegrees);

    [return: NotNullIfNotNull(nameof(contours))]
    static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Mirror(IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contours, bool mirrored) =>
        mirrored && contours != null
            ? [.. contours.Select(_ => (IReadOnlyList<(double X, double Y)>) [.. _.Select(point => (1 - point.X, point.Y))])]
            : contours;

    static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? ResolveSubpaths(OpenXmlElement? properties, double width, double height)
    {
        if (properties == null)
        {
            return null;
        }

        // A custom geometry wins; otherwise a preset richer than rect/ellipse is built into contours.
        return ShapeParser.ExtractSubpaths(properties, width, height) ??
               PresetShapeGeometry.TryBuild(properties.GetFirstChild<A.PresetGeometry>(), width, height);
    }

    static ImageCrop? ReadCrop(OpenXmlElement blipFill)
    {
        var rectangle = blipFill.GetFirstChild<A.SourceRectangle>();
        if (rectangle == null)
        {
            return null;
        }

        // a:srcRect edges are thousandths of a percent of the source image.
        const double scale = 100000.0;
        var crop = new ImageCrop
        {
            Left = (rectangle.Left?.Value ?? 0) / scale,
            Top = (rectangle.Top?.Value ?? 0) / scale,
            Right = (rectangle.Right?.Value ?? 0) / scale,
            Bottom = (rectangle.Bottom?.Value ?? 0) / scale
        };

        if (crop.IsCropped)
        {
            return crop;
        }

        return null;
    }

    /// <summary>
    /// The cascade a shape's text resolves through. Ordered most specific first; the master's
    /// <c>p:txStyles</c> entry is chosen by the placeholder's kind, matching PowerPoint.
    /// </summary>
    static TextStyleChain BuildChain(
        P.Shape shape,
        SlidePlaceholders placeholders,
        OpenXmlElement? defaultTextStyle,
        P.SlideMaster? master)
    {
        var placeholder = SlidePlaceholders.Placeholder(shape);

        // Layout THEN master placeholder list styles, then the master's txStyles list for this
        // placeholder kind, then the presentation default. Taking only the nearest match would drop
        // the master's contribution whenever a layout declares the placeholder at all — which every
        // layout does, usually with an empty a:lstStyle.
        return new([
            shape.TextBody?.ListStyle,
            .. placeholders.Matches(placeholder)
                .Select(OpenXmlElement? (_) => _.TextBody?.ListStyle),
            FontReferenceStyle(shape.ShapeStyle),
            MasterStyle(master, placeholder),
            defaultTextStyle
        ]);
    }

    // A shape style's a:fontRef colour, as a list style of that colour at every level. Probed in
    // PowerPoint 16 (2026-11-30): it loses to the run's own colour and the shape's a:lstStyle, and
    // wins over the master's text styles, for a placeholder as for a plain shape. PowerPoint gives
    // every shape it inserts an lt1 one, while otherStyle and defaultTextStyle say tx1, so ranked
    // below them the text on a filled shape drew black.
    static A.ListStyle? FontReferenceStyle(OpenXmlElement? style)
    {
        var color = style?.GetFirstChild<A.FontReference>()?.FirstChild;
        if (color == null)
        {
            return null;
        }

        return new(
            new A.Level1ParagraphProperties(Colored()),
            new A.Level2ParagraphProperties(Colored()),
            new A.Level3ParagraphProperties(Colored()),
            new A.Level4ParagraphProperties(Colored()),
            new A.Level5ParagraphProperties(Colored()),
            new A.Level6ParagraphProperties(Colored()),
            new A.Level7ParagraphProperties(Colored()),
            new A.Level8ParagraphProperties(Colored()),
            new A.Level9ParagraphProperties(Colored()));

        A.DefaultRunProperties Colored() =>
            new(new A.SolidFill(color.CloneNode(true)));
    }

    // The master's title / body / other list for the placeholder's kind, the same three-way split
    // PowerPoint applies. A shape that is not a placeholder takes the "other" list.
    static OpenXmlElement? MasterStyle(P.SlideMaster? master, P.PlaceholderShape? placeholder)
    {
        var styles = master?.TextStyles;
        if (styles == null)
        {
            return null;
        }

        // Asked before TypeOf, which reads a placeholder with no type as body (§19.3.1.36) and so
        // read a shape with no placeholder at all as body too: every plain shape and text box drew
        // the body's bullet and hanging indent
        if (placeholder == null)
        {
            return styles.OtherStyle;
        }

        return SlidePlaceholders.TypeOf(placeholder) switch
        {
            "title" => styles.TitleStyle,
            "body" or "subTitle" or "obj" => styles.BodyStyle,
            _ => styles.OtherStyle
        };
    }

    /// <summary>
    /// PowerPoint bakes the shrink it applied to overflowing text into
    /// <c>a:normAutofit/@fontScale</c> (thousandths of a percent). Honouring it is what keeps a
    /// dense content placeholder inside its box — 31 of the 40 corpus decks carry one.
    /// </summary>
    static double FontScale(OpenXmlElement? textBody)
    {
        var scale = textBody?.GetFirstChild<A.BodyProperties>()?
            .GetFirstChild<A.NormalAutoFit>()?.FontScale?.Value;
        if (scale is > 0)
        {
            return scale.Value / 100000.0;
        }

        return 1;
    }

    static bool HasVisibleText(OpenXmlElement? textBody) =>
        textBody != null &&
        textBody.Descendants<A.Text>().Any(_ => !string.IsNullOrWhiteSpace(_.Text));
}
