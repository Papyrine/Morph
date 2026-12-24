using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OoxmlRun = DocumentFormat.OpenXml.Wordprocessing.Run;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// A drawing: inline and anchored pictures, charts and groups, and how they wrap.
/// </summary>
sealed partial class DocumentParser
{
    // Whether what is being read is the text of a text box.
    bool inTextBox;

    /// <summary>
    /// What says where a drawing floats; null for one in a line of text. Word keeps every picture in a text
    /// box's text in its line, one with an anchor too. Word-probed (2026-12-24, a 40x30pt picture after "one" in
    /// a box): anchored to the page, to its paragraph and with text wrapped square around it, it stood where the
    /// same picture stands with no anchor, whatever offset the anchor gave.
    /// </summary>
    DW.Anchor? AnchorOf(Drawing drawing) =>
        inTextBox ? null : drawing.GetFirstChild<DW.Anchor>();

    /// <summary>
    /// Parses a drawing that stands in a line of text (<see cref="AnchorOf"/>) and returns it as a Run.
    /// Null when it holds nothing that can be drawn.
    /// </summary>
    Run? TryParseInlineImageRun(Drawing drawing, MainDocumentPart mainPart, RunProperties runProps)
    {
        var hostPart = ResolveHostPart(drawing, mainPart);
        // Inline WordprocessingGroup — parse the contained shapes into an inline shape-group
        // run so the renderer can draw the icon inline (down-arrows on heading rows, accent
        // arrow accents on cover pages, etc.).
        var wpgGroup = drawing.OutsideText().OfType<WPG.WordprocessingGroup>().FirstOrDefault();
        if (wpgGroup != null)
        {
            return ParseInlineShapeGroupRun(drawing, wpgGroup, hostPart, mainPart, runProps);
        }

        // An inline chart (a:graphicData holding a c:chart reference to a chart part).
        if (drawing
                .OutsideText()
                .FirstOrDefault(_ => _ is
                {
                    LocalName: "chart",
                    Parent.LocalName: "graphicData"
                }) is { } chartReference)
        {
            return ParseInlineChartRun(drawing, chartReference, hostPart, runProps);
        }

        // A text box alone in the line
        var standaloneWsp = drawing.OutsideText().OfType<WPS.WordprocessingShape>().FirstOrDefault();
        if (standaloneWsp != null &&
            ParseInlineTextBoxRun(drawing, standaloneWsp, mainPart, runProps) is { } textBoxRun)
        {
            return textBoxRun;
        }

        if (standaloneWsp != null &&
            ParseInlineShapeRun(drawing, standaloneWsp, mainPart, runProps) is { } shapeRun)
        {
            return shapeRun;
        }

        // Find the pic element
        var pic = drawing.OutsideText().FirstOrDefault(_ => _.LocalName == "pic");
        if (pic == null)
        {
            return null;
        }

        // Get the picture's shape properties for size (same approach as ParseDrawingElements)
        var spPr = pic.Elements().FirstOrDefault(_ => _.LocalName == "spPr");

        var xfrm = spPr?.Elements().FirstOrDefault(_ => _.LocalName == "xfrm");
        if (xfrm == null)
        {
            return null;
        }

        // Get image extent from pic's spPr (more reliable than inline.Extent for some documents)
        long picWidth = 0, picHeight = 0;
        var ext = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "ext");
        if (ext != null)
        {
            var attributes = ext.GetAttributes();
            long.TryParse(attributes.AttributeValue("cx"), out picWidth);
            long.TryParse(attributes.AttributeValue("cy"), out picHeight);
        }

        if (picWidth == 0 || picHeight == 0)
        {
            return null;
        }

        // Rotation (a:xfrm/@rot, in 60,000ths of a degree, clockwise)
        var rotationDegrees = ReadRotationDegrees(xfrm);

        // But where the drawing's own wp:extent disagrees with the picture's a:ext, Word draws and
        // lays the picture out at the drawing's: newsletters/02's photo declares 320.65 x 186.94pt
        // there and 324.5 x 189.2 in its a:ext, and Word's XPS draws it 320.58 x 186.9 (2026-10-31).
        // Eight corpus pictures disagree, every one by 0.3-1.3%, the drawing's the smaller.
        if (rotationDegrees == 0 &&
            drawing.Descendants<DW.Extent>().FirstOrDefault() is {Cx.Value: > 0, Cy.Value: > 0} drawingExtent)
        {
            picWidth = drawingExtent.Cx.Value;
            picHeight = drawingExtent.Cy.Value;
        }

        var widthPoints = picWidth / OoxmlUnits.EmusPerPoint;
        var heightPoints = picHeight / OoxmlUnits.EmusPerPoint;
        var (flipHorizontal, flipVertical) = ReadFlips(xfrm);

        // Find the blip (image reference)
        var blipFill = pic.Elements().FirstOrDefault(_ => _.LocalName == "blipFill");
        if (blipFill == null)
        {
            return null;
        }

        var (clipToEllipse, clipSubpaths) = BlipReader.ReadPictureClip(spPr, widthPoints, heightPoints);
        var crop = BlipReader.OverOutline(BlipReader.ReadCrop(blipFill), clipSubpaths);

        // a:grayscl / a:duotone on the pic's blip (brochures/03's grey circle photo is an inline pic).
        var inlineBlip = blipFill.Descendants().FirstOrDefault(_ => _.LocalName == "blip");
        var (inlineColorEffect, inlineDuotoneColorHex, inlineDuotoneLightColorHex) = BlipReader.ReadBlipColorEffect(
            inlineBlip,
            currentThemeColors);
        var inlineOpacity = BlipReader.ReadBlipOpacity(inlineBlip);

        if (ReadBlipImage(blipFill, hostPart) is not { } image)
        {
            return null;
        }

        return new()
        {
            Text = "",
            Properties = runProps,
            InlineImageData = image.Data,
            InlineImageWidthPoints = widthPoints,
            InlineImageHeightPoints = heightPoints,
            InlineImageContentType = image.ContentType,
            InlineImageDescription = ReadImageDescription(pic, drawing),
            InlineImageRasterFallbackData = image.RasterFallbackData,
            InlineImageRasterFallbackContentType = image.RasterFallbackContentType,
            InlineImageRotationDegrees = rotationDegrees,
            InlineImageFlipHorizontal = flipHorizontal,
            InlineImageFlipVertical = flipVertical,
            InlineImageCrop = crop,
            InlineImageColorEffect = inlineColorEffect,
            InlineImageDuotoneColorHex = inlineDuotoneColorHex,
            InlineImageDuotoneLightColorHex = inlineDuotoneLightColorHex,
            InlineImageOpacity = inlineOpacity,
            InlineImageOutline = ReadPictureOutline(spPr),
            InlineImageEffectExtent = QuarterTurned(ReadEffectExtent(drawing), widthPoints, heightPoints, rotationDegrees),
            InlineImageClipToEllipse = clipToEllipse,
            InlineImageClipSubpaths = clipSubpaths,
            Source = AnchorSource(drawing)
        };
    }

    // wp:effectExtent — the room Word reserves around an inline picture's extent for its outline and
    // effects (ImageEffectExtent). Absent or all-zero reads as null.
    static ImageEffectExtent? ReadEffectExtent(OpenXmlElement drawing)
    {
        var effectExtent = drawing.Descendants<DW.EffectExtent>().FirstOrDefault();
        if (effectExtent == null)
        {
            return null;
        }

        var left = (effectExtent.LeftEdge?.Value ?? 0) / OoxmlUnits.EmusPerPoint;
        var top = (effectExtent.TopEdge?.Value ?? 0) / OoxmlUnits.EmusPerPoint;
        var right = (effectExtent.RightEdge?.Value ?? 0) / OoxmlUnits.EmusPerPoint;
        var bottom = (effectExtent.BottomEdge?.Value ?? 0) / OoxmlUnits.EmusPerPoint;
        if (left == 0 &&
            top == 0 &&
            right == 0 &&
            bottom == 0)
        {
            return null;
        }

        return new(left, top, right, bottom);
    }

    /// <summary>
    /// The layout box of an inline drawing turned a quarter: in compatibility modes 14 and 15 Word lays
    /// a picture, shape or group turned into [45°, 135°) or [225°, 315°) out with its width and height
    /// swapped, and draws it at its own size centred in that box. Word-probed (_probe_inlinerot, Word 16,
    /// 2026-12-15): a 144x36pt rectangle, group or picture after "X" and before "Y" takes 144pt of the
    /// line and a 36pt line at 0°, 30°, 44°, 136° and 200°, and 36pt and a 144pt line at 46°, 90°, 134°
    /// and 270°, a 36x144pt one the other way round; never its turned bounding box. In mode 12, and in
    /// a document that declares no mode, none is swapped. inline_group_rotation's Main Course group,
    /// 126.9pt wide and 130.1pt tall and turned 90°, ends its line 3.2pt higher for it. The swap is
    /// carried as the effect edges the box takes on each side, negative where it is narrower than the
    /// drawing, so the line reserves the swapped box and the drawing keeps its place in the middle.
    /// </summary>
    ImageEffectExtent? QuarterTurned(ImageEffectExtent? effectExtent, double widthPoints, double heightPoints, double rotationDegrees)
    {
        var degrees = (rotationDegrees % 360 + 360) % 360;
        if (compatibilityMode < 14 ||
            !(degrees is >= 45 and < 135 or >= 225 and < 315) ||
            widthPoints == heightPoints)
        {
            return effectExtent;
        }

        var grow = (heightPoints - widthPoints) / 2;
        var edges = effectExtent ?? new(0, 0, 0, 0);
        return new(edges.Left + grow, edges.Top - grow, edges.Right + grow, edges.Bottom - grow);
    }

    // A picture's own a:ln: the solid line Word's picture styles stroke on the picture edge (see
    // ImageOutline). Null without an a:ln, with a:noFill or no colour: a theme line reference never
    // applies to a picture. One that names no width is 0.75pt wide, in a line of text and floating
    // (Word 16's XPS, 2026-12-24).
    ImageOutline? ReadPictureOutline(OpenXmlElement? shapeProperties)
    {
        var outline = shapeProperties?.GetFirstChild<A.Outline>();
        if (outline == null || outline.GetFirstChild<A.NoFill>() != null || outline.GetFirstChild<A.SolidFill>() is not { } solidFill)
        {
            return null;
        }

        var width = outline.Width?.Value / OoxmlUnits.EmusPerPoint ?? 0.75;
        if (width <= 0)
        {
            return null;
        }

        var colorHex = ExtractFirstFillColor(solidFill);
        if (colorHex == null)
        {
            return null;
        }

        // Without a bevel Word strokes a picture's line outside its extent for ctr and in alike; a
        // bevelled picture goes through Word's 3-D path, which lays the line as a:ln/@algn says.
        var placement = ImageOutlinePlacement.Outside;
        if (shapeProperties!.GetFirstChild<A.Shape3DType>()?.GetFirstChild<A.BevelTop>() != null)
        {
            placement = outline.Alignment?.Value == A.PenAlignmentValues.Insert
                ? ImageOutlinePlacement.Inside
                : ImageOutlinePlacement.Centred;
        }

        return new(width, colorHex, ShapeParser.ExtractSolidFillAlpha(solidFill), placement);
    }

    // The a:blip extension that carries the vector original of an Office icon. When present the
    // SVG is the primary image and the a:blip raster becomes a fallback for backends that can't
    // rasterize SVG; without it the raster is the primary image.
    const string svgBlipExtensionUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    /// <summary>
    /// Resolves the image bytes a <c>blipFill</c> points at. Null when the blip is missing or
    /// resolves to an empty part.
    /// </summary>
    (byte[] Data, string? ContentType, byte[]? RasterFallbackData, string? RasterFallbackContentType)?
        ReadBlipImage(OpenXmlElement blipFill, OpenXmlPart hostPart)
    {
        var blip = blipFill.Descendants().FirstOrDefault(_ => _.LocalName == "blip");
        if (blip != null &&
            bindings?.PictureOf(blip) is { } bound)
        {
            return (bound.Data, bound.ContentType, null, null);
        }

        if (blip?.AttributeValue("embed") is not { } embed)
        {
            return null;
        }

        byte[]? imageData = null;
        string? contentType = null;
        byte[]? rasterFallbackData = null;
        string? rasterFallbackContentType = null;

        var extLst = blip.Elements().FirstOrDefault(_ => _.LocalName == "extLst");
        if (extLst != null)
        {
            foreach (var extEl in extLst.Elements().Where(_ => _.LocalName == "ext"))
            {
                if (extEl.AttributeValue("uri") != svgBlipExtensionUri)
                {
                    continue;
                }

                var svgBlip = extEl.Descendants().FirstOrDefault(_ => _.LocalName == "svgBlip");
                if (svgBlip?.AttributeValue("embed") is not { } svgEmbed)
                {
                    continue;
                }

                if (hostPart.PartOrNull(svgEmbed) is not { } svgSource)
                {
                    continue;
                }

                imageData = GetPartBytes(svgSource);
                contentType = "image/svg+xml";
            }
        }

        if (hostPart.PartOrNull(embed) is ImagePart imagePart)
        {
            var rasterBytes = GetPartBytes(imagePart);
            if (rasterBytes.Length > 0)
            {
                if (imageData == null)
                {
                    imageData = rasterBytes;
                    contentType = imagePart.ContentType;
                }
                else
                {
                    rasterFallbackData = rasterBytes;
                    rasterFallbackContentType = imagePart.ContentType;
                }
            }
        }

        if (imageData is not {Length: > 0})
        {
            return null;
        }

        return (imageData, contentType, rasterFallbackData, rasterFallbackContentType);
    }

    Run? ParseInlineShapeGroupRun(Drawing drawing, WPG.WordprocessingGroup wpgGroup, OpenXmlPart hostPart, MainDocumentPart mainPart, RunProperties runProps)
    {
        // Inline drawings carry their displayed size on <wp:extent>; the wpg's own xfrm gives
        // the child coordinate space we treat as 0..ChildExtX × 0..ChildExtY.
        var extent = drawing.Descendants<DW.Extent>().FirstOrDefault();
        if (extent?.Cx == null || extent.Cy == null)
        {
            return null;
        }

        // wp:effectExtent reserves layout space for shape effects (shadows, outlines that
        // visually extend past the bounding box). Word lays inline drawings out at
        // (extent + effectExtent) so adjacent icons get a visible gap; honouring it here
        // keeps the connector-line groups (e.g. arrow icons) from packing tight.
        var effectExtent = drawing.Descendants<DW.EffectExtent>().FirstOrDefault();
        var effectL = effectExtent?.LeftEdge?.Value ?? 0;
        var effectT = effectExtent?.TopEdge?.Value ?? 0;
        var effectR = effectExtent?.RightEdge?.Value ?? 0;
        var effectB = effectExtent?.BottomEdge?.Value ?? 0;

        var outerCx = extent.Cx.Value + effectL + effectR;
        var outerCy = extent.Cy.Value + effectT + effectB;
        var widthPoints = outerCx / OoxmlUnits.EmusPerPoint;
        var heightPoints = outerCy / OoxmlUnits.EmusPerPoint;
        if (widthPoints <= 0 || heightPoints <= 0)
        {
            return null;
        }

        var grpSpPr = wpgGroup.GetFirstChild<WPG.GroupShapeProperties>();
        var grpXfrm = grpSpPr?.GetFirstChild<A.TransformGroup>();
        var chExt = grpXfrm?.ChildExtents;
        var childExtentX = (double) (chExt?.Cx ?? extent.Cx.Value);
        var childExtentY = (double) (chExt?.Cy ?? extent.Cy.Value);
        var chOffX = (double) (grpXfrm?.ChildOffset?.X ?? 0);
        var chOffY = (double) (grpXfrm?.ChildOffset?.Y ?? 0);
        if (childExtentX <= 0 || childExtentY <= 0)
        {
            return null;
        }

        var rotationDegrees = grpXfrm?.Rotation?.Value is { } rot ? rot / 60000.0 : 0;

        // Shift each child's position by the effect-padding offset so it lines up with the inner
        // (extent) box inside the outer (extent + effectExtent) frame. The renderer scales the
        // entire outer rectangle into the inline fragment, so without the offset every shape
        // would land in the top-left padding region.
        var paddingX = effectL * (childExtentX / extent.Cx.Value);
        var paddingY = effectT * (childExtentY / extent.Cy.Value);

        var shapes = new List<GroupShape>();
        var members = new List<InlineMember>();
        var box = (Left: effectL / OoxmlUnits.EmusPerPoint, Top: effectT / OoxmlUnits.EmusPerPoint, Width: extent.Cx.Value / OoxmlUnits.EmusPerPoint, Height: extent.Cy.Value / OoxmlUnits.EmusPerPoint);
        foreach (var child in GroupDrawables(wpgGroup))
        {
            if (child is WPS.WordprocessingShape wsp)
            {
                // A member that holds text, or a fill a GroupShape cannot, is placed as one of a floating group is
                var place = new AnchorPositioning
                {
                    HorizontalPositionPoints = box.Left,
                    VerticalPositionPoints = box.Top
                };
                DocumentElement? floating =
                    ParseTextBoxFromShape(wsp, place, Transform(composeFlips: false), behindText: false, mainPart);
                floating ??= ParseRichShape(wsp, place, Transform(composeFlips: true), mainPart);
                if (floating != null)
                {
                    members.Add(new(shapes.Count, floating));
                    continue;
                }

                AccumulatedTransform Transform(bool composeFlips) =>
                    AccumulatedTransform.Of(wsp, grpXfrm?.ChildOffset?.X ?? 0, grpXfrm?.ChildOffset?.Y ?? 0, extent.Cx.Value / childExtentX, extent.Cy.Value / childExtentY, composeFlips);

                var shapeProps = wsp.GetFirstChild<WPS.ShapeProperties>();
                var shapeXfrm = shapeProps?.GetFirstChild<A.Transform2D>();
                if (shapeProps == null || shapeXfrm?.Offset == null || shapeXfrm.Extents == null)
                {
                    continue;
                }

                // Word's brochure templates paint a whole cluster (brochures/06's accent stripes, its balloon
                // silhouette) by filling the wpg:wgp once and letting each rect inherit it (a:grpFill).
                var fill = WordShapeFill.Read(wsp, themePart, currentThemeColors);
                var stroke = ReadGroupStroke(shapeProps, wsp.GetFirstChild<WPS.ShapeStyle>()?.LineReference);

                // A wps:wsp can be picture-filled the same way a pic:pic is (Word's "fill a
                // shape with a picture" — newsletters/03 stores its inset photos as blip-filled
                // rects inside inline groups).
                var wspBlipFill = shapeProps.GetFirstChild<A.BlipFill>();
                var blipImage = wspBlipFill != null ? ReadBlipImage(wspBlipFill, hostPart) : null;

                // A line of no stroke draws nothing, as a rectangle does, and is as much a part of the group
                var geometry = MapGroupGeometry(shapeProps);
                if (geometry == GroupShapeGeometry.Line &&
                    stroke.WidthEmu <= 0)
                {
                    geometry = GroupShapeGeometry.Rectangle;
                }

                // Office works a geometry out at the size it is drawn at, not at the one its group stretches
                var untouched = PlaceGroupMember(wsp, shapeXfrm, geometry, subpaths: null, turnable: false);
                var drawnWidth = (untouched.Width * extent.Cx.Value / childExtentX).EmuToPoints();
                var drawnHeight = (untouched.Height * extent.Cy.Value / childExtentY).EmuToPoints();
                if (blipImage == null &&
                    ShapeParser.Layers(shapeProps, drawnWidth, drawnHeight) is { } layers)
                {
                    foreach (var layer in layers)
                    {
                        shapes.Add(Member(layer.Subpaths, layer));
                    }
                }
                else
                {
                    shapes.Add(Member(
                        ShapeParser.ExtractSubpaths(shapeProps, drawnWidth, drawnHeight)
                        ?? PresetShapeGeometry.TryBuild(shapeProps.GetFirstChild<A.PresetGeometry>(), drawnWidth, drawnHeight),
                        null));
                }

                GroupShape Member(IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths, ShapeLayer? layer)
                {
                    var member = PlaceGroupMember(wsp, shapeXfrm, geometry, subpaths, turnable: blipImage == null);
                    return new()
                    {
                        X = member.X - chOffX + paddingX,
                        Y = member.Y - chOffY + paddingY,
                        Width = member.Width,
                        Height = member.Height,
                        ColorHex = stroke.ColorHex,
                        LineWidthEmu = layer is {Stroked: false} ? 0 : stroke.WidthEmu,
                        LineAlpha = stroke.Alpha,
                        LineDashPattern = stroke.DashPattern,
                        RoundCap = shapeProps.GetFirstChild<A.Outline>()?.CapType?.Value == A.LineCapValues.Round,
                        SquareCap = shapeProps.GetFirstChild<A.Outline>()?.CapType?.Value == A.LineCapValues.Square,
                        FlipVertical = member.FlipVertical,
                        FlipHorizontal = member.FlipHorizontal,
                        Geometry = geometry,
                        Subpaths = member.Subpaths,
                        OpenOutline = layer is {Open: true},
                        FillColorHex = layer is {Filled: false} ? null : fill.ColorHex?.Shaded(layer?.Shade ?? 0),
                        FillAlpha = fill.Alpha,
                        Shadow = ReadOuterShadow(shapeProps),
                        ImageData = blipImage?.Data,
                        ImageContentType = blipImage?.ContentType,
                        ImageRasterFallbackData = blipImage?.RasterFallbackData,
                        ImageCrop = wspBlipFill != null ? BlipReader.OverOutline(BlipReader.ReadCrop(wspBlipFill), subpaths) : null
                    };
                }
            }
            else if (child is PIC.Picture picture)
            {
                var picProps = picture.ShapeProperties;
                var picXfrm = picProps?.Transform2D;
                if (picProps == null ||
                    picXfrm?.Offset == null ||
                    picXfrm.Extents == null ||
                    picture.BlipFill == null ||
                    ReadBlipImage(picture.BlipFill, hostPart) is not { } image)
                {
                    continue;
                }

                // pic:spPr carries the shape the picture is cropped to (Word's circular "picture
                // style") and the ring drawn around it, the same way a wps:wsp carries its own.
                // A picture has no wps:style, so its outline width has to be explicit.
                var picStroke = ReadGroupStroke(picProps, lineReference: null);
                var member = PlaceGroupMember(picture, picXfrm, GroupShapeGeometry.Rectangle, subpaths: null, turnable: false);

                shapes.Add(
                    new()
                    {
                        X = member.X - chOffX + paddingX,
                        Y = member.Y - chOffY + paddingY,
                        Width = member.Width,
                        Height = member.Height,
                        ColorHex = picStroke.ColorHex,
                        LineWidthEmu = picStroke.WidthEmu,
                        LineAlpha = picStroke.Alpha,
                        ImageDescription = ReadImageDescription(picture, drawing),
                        Geometry = MapGroupGeometry(picProps),
                        Shadow = ReadOuterShadow(picProps),
                        ImageData = image.Data,
                        ImageContentType = image.ContentType,
                        ImageRasterFallbackData = image.RasterFallbackData,
                        ImageCrop = BlipReader.ReadCrop(picture.BlipFill)
                    });
            }
        }

        // One that draws nothing keeps its room in the line all the same, as a shape alone does

        // Stretch the child coord space by the same outer/inner ratio so shape coordinates
        // (now padded above) map correctly into the rendered outer rectangle.
        var outerChildExtentX = childExtentX * outerCx / extent.Cx.Value;
        var outerChildExtentY = childExtentY * outerCy / extent.Cy.Value;

        return new()
        {
            Text = "",
            Properties = runProps,
            InlineImageWidthPoints = widthPoints,
            InlineImageHeightPoints = heightPoints,
            // The group's effect edges are drawn inside its box here, so a quarter turn swaps the extent alone.
            InlineImageEffectExtent = QuarterTurned(null, extent.Cx.Value / OoxmlUnits.EmusPerPoint, extent.Cy.Value / OoxmlUnits.EmusPerPoint, rotationDegrees),
            InlineShapeGroup = new()
            {
                ChildExtentX = outerChildExtentX,
                ChildExtentY = outerChildExtentY,
                RotationDegrees = rotationDegrees,
                // about the centre of the extent, inside the box its effect edges widen
                PivotX = (effectL + extent.Cx.Value / 2.0) / outerCx,
                PivotY = (effectT + extent.Cy.Value / 2.0) / outerCy,

                // In compatibility mode 12, and in a document that declares no mode, Word draws the
                // group its left and top effect edges further in AGAIN, past the inner box; in modes
                // 14 and 15 it draws it at the inner box. Word-probed (_probe_arrowmode): one arrow
                // group (effect edges 13.5pt left, 12pt top) alone on a line at the 72pt margin has
                // its ink from x=72.0 in modes 15 and 14 and from x=85.4 in mode 12, and from y=94.6
                // against y=106.6; after two letters of text the same 13.4pt and 12.0pt. On
                // inline_shape_arrows, which declares no mode, a 6pt-stroked arrow with edges of 5pt
                // sits 5.3pt further in both ways. The frame the line reserves does not change with
                // it: a second arrow starts 75.4pt after the first in every mode, the extent and its
                // two side edges, so in mode 12 the ink runs past its frame on the right and at the
                // foot. business-plans/12 holds the same arrows in mode 15, at the inner box.
                DrawOffsetXPoints = compatibilityMode <= 12 ? effectL / OoxmlUnits.EmusPerPoint : 0,
                DrawOffsetYPoints = compatibilityMode <= 12 ? effectT / OoxmlUnits.EmusPerPoint : 0,
                Shapes = shapes,
                Members = members,
                Box = (widthPoints, heightPoints),
                Extent = box
            }
        };
    }

    /// <summary>
    /// An inline chart: its box on the line, and the chart read as the model a sheet's charts use
    /// (<see cref="ChartReader"/>), which layout composes into the box with its title, legend, axes and
    /// data labels (<c>ChartComposer</c>) for every chart kind the reader knows. Null for one it cannot read.
    /// </summary>
    Run? ParseInlineChartRun(Drawing drawing, OpenXmlElement chartReference, OpenXmlPart hostPart, RunProperties runProps)
    {
        var extent = drawing.Descendants<DW.Extent>().FirstOrDefault();
        var relationshipId = chartReference.GetAttributes().FirstOrDefault(_ => _.LocalName == "id").Value;
        if (extent?.Cx == null || extent.Cy == null || extent.Cx.Value <= 0 || extent.Cy.Value <= 0 || string.IsNullOrEmpty(relationshipId))
        {
            return null;
        }

        if (!hostPart.TryGetPartById(relationshipId, out var chartPart))
        {
            return null;
        }

        if (new ChartReader(currentThemeColors, currentThemeFonts, culture).Read(ChartReader.Root(chartPart)) is not { } model)
        {
            return null;
        }

        return new()
        {
            Text = "",
            Properties = runProps,
            InlineImageWidthPoints = extent.Cx.Value / OoxmlUnits.EmusPerPoint,
            InlineImageHeightPoints = extent.Cy.Value / OoxmlUnits.EmusPerPoint,
            InlineChart = model
        };
    }

    /// <summary>
    /// An anchored chart (<c>c:chart</c> under a <c>wp:anchor</c>): its box at the anchor's position, with the
    /// chart read as the model a sheet's charts use, so it is composed and placed as they are. Null when the
    /// drawing holds no chart, or one the reader cannot read.
    /// </summary>
    FloatingChartElement? AnchoredChart(Drawing drawing, DW.Anchor anchor, OpenXmlPart hostPart)
    {
        if (drawing
                .OutsideText()
                .FirstOrDefault(_ => _ is
                {
                    LocalName: "chart",
                    Parent.LocalName: "graphicData"
                }) is not { } chartReference ||
            anchor.Extent is not
            {
                Cx:
                {
                    Value: > 0
                } width,
                Cy:
                {
                    Value: > 0
                } height
            } ||
            chartReference.GetAttributes().FirstOrDefault(_ => _.LocalName == "id").Value is not {Length: > 0} relationshipId ||
            hostPart.PartOrNull(relationshipId) is not { } chartPart ||
            ChartReader.Root(chartPart) is not { } chartSpace ||
            new ChartReader(currentThemeColors, currentThemeFonts, culture).Read(chartSpace) is not { } model)
        {
            return null;
        }

        var positioning = anchor.ParsePositioning(0, 0, anchorAlignmentPage);
        return new()
        {
            Chart = model,
            WidthPoints = width.Value / OoxmlUnits.EmusPerPoint,
            HeightPoints = height.Value / OoxmlUnits.EmusPerPoint,
            HorizontalPositionPoints = positioning.HorizontalPositionPoints,
            VerticalPositionPoints = positioning.VerticalPositionPoints,
            HorizontalAnchor = positioning.HorizontalAnchor,
            VerticalAnchor = positioning.VerticalAnchor,
            RelativeHeight = positioning.RelativeHeight
        };
    }

    static double ReadRotationDegrees(OpenXmlElement xfrm)
    {
        if (xfrm.AttributeValue("rot") is { } rotValue &&
            long.TryParse(rotValue, out var rot60000ths))
        {
            return rot60000ths / 60000.0;
        }

        return 0;
    }

    /// <summary>Reads the mirror flags from an <c>a:xfrm</c> (<c>@flipH</c>/<c>@flipV</c>).</summary>
    static (bool FlipHorizontal, bool FlipVertical) ReadFlips(OpenXmlElement xfrm) =>
        (xfrm.AttributeValue("flipH") is "1" or "true",
            xfrm.AttributeValue("flipV") is "1" or "true");

    // Alt text for a picture: the picture's own pic:cNvPr wins (most specific — e.g. per-image
    // inside a group), falling back to the drawing-level wp:docPr. @descr is Word's "Description"
    // alt-text field; @title ("Title") is the secondary fallback. The auto-generated @name
    // ("Picture 1") is never used — it is a shape name, not alt text.
    static string? ReadImageDescription(OpenXmlElement pic, Drawing drawing)
    {
        return Describe(pic.Descendants().FirstOrDefault(_ => _.LocalName == "cNvPr"))
               ?? Describe(drawing.Descendants().FirstOrDefault(_ => _.LocalName == "docPr"));

        static string? Describe(OpenXmlElement? properties)
        {
            if (properties == null)
            {
                return null;
            }

            if (properties.AttributeValue("descr").TryTrim(out var descr))
            {
                return descr;
            }

            if (properties.AttributeValue("title").TryTrim(out var title))
            {
                return title;
            }

            return null;
        }
    }

    /// <summary>
    /// Parses all images from a drawing element, including multiple images in groups.
    /// </summary>
    List<DocumentElement> ParseDrawingElements(Drawing drawing, MainDocumentPart mainPart, Dictionary<DocumentElement, OpenXmlElement>? childSources = null)
    {
        var hostPart = ResolveHostPart(drawing, mainPart);
        var result = new List<DocumentElement>();

        var anchor = AnchorOf(drawing);

        // An anchored chart floats where its anchor puts it, composed at layout like a sheet's chart
        // (Fragmenter.PlaceChart); an inline one is a run on its line (ParseInlineChartRun).
        if (anchor != null &&
            AnchoredChart(drawing, anchor, hostPart) is { } floatingChart)
        {
            result.Add(floatingChart);
            return result;
        }

        // Get the group transform if present (for coordinate system)
        long groupOffsetX = 0, groupOffsetY = 0;
        double groupScaleX = 1.0, groupScaleY = 1.0;

        var grpSpPr = drawing.Descendants().FirstOrDefault(_ => _.LocalName == "grpSpPr");
        if (grpSpPr != null)
        {
            var xfrm = grpSpPr.Elements().FirstOrDefault(_ => _.LocalName == "xfrm");
            if (xfrm != null)
            {
                // Get child extents for scaling
                var chOff = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "chOff");
                var chExt = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "chExt");
                var ext = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "ext");

                if (chOff != null)
                {
                    var attributes = chOff.GetAttributes();
                    long.TryParse(attributes.AttributeValue("x"), out groupOffsetX);
                    long.TryParse(attributes.AttributeValue("y"), out groupOffsetY);
                }

                if (chExt != null &&
                    ext != null)
                {
                    var chExtAttributes = chExt.GetAttributes();
                    var extAttributes = ext.GetAttributes();
                    var chCx = chExtAttributes.AttributeValue("cx");
                    var chCy = chExtAttributes.AttributeValue("cy");
                    var extCx = extAttributes.AttributeValue("cx");
                    var extCy = extAttributes.AttributeValue("cy");

                    if (chCx != null &&
                        extCx != null &&
                        long.TryParse(chCx, out var childWidth) &&
                        long.TryParse(extCx, out var actualWidth) &&
                        childWidth > 0)
                    {
                        groupScaleX = (double) actualWidth / childWidth;
                    }

                    if (chCy != null &&
                        extCy != null &&
                        long.TryParse(chCy, out var childHeight) &&
                        long.TryParse(extCy, out var actualHeight) &&
                        childHeight > 0)
                    {
                        groupScaleY = (double) actualHeight / childHeight;
                    }
                }
            }
        }

        // Find ALL pic elements (including in groups)
        var pics = drawing.OutsideText().Where(_ => _.LocalName == "pic").ToList();

        foreach (var pic in pics)
        {
            // Get the picture's shape properties for position/size
            var spPr = pic.Elements().FirstOrDefault(_ => _.LocalName == "spPr");
            if (spPr == null)
            {
                continue;
            }

            var xfrm = spPr.Elements().FirstOrDefault(_ => _.LocalName == "xfrm");
            if (xfrm == null)
            {
                continue;
            }

            long picOffsetX = 0, picOffsetY = 0;
            var off = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "off");
            if (off != null)
            {
                var attributes = off.GetAttributes();
                long.TryParse(attributes.AttributeValue("x"), out picOffsetX);
                long.TryParse(attributes.AttributeValue("y"), out picOffsetY);
            }

            long picWidth = 0, picHeight = 0;
            var ext = xfrm.Elements().FirstOrDefault(_ => _.LocalName == "ext");
            if (ext != null)
            {
                var attributes = ext.GetAttributes();
                long.TryParse(attributes.AttributeValue("cx"), out picWidth);
                long.TryParse(attributes.AttributeValue("cy"), out picHeight);
            }

            if (picWidth == 0 || picHeight == 0)
            {
                continue;
            }

            // The accumulated transform from all ancestor grpSp groups.
            var accumTransform = AccumulatedTransform.Of(pic, groupOffsetX, groupOffsetY, groupScaleX, groupScaleY, composeFlips: true);

            var (finalX, finalY, finalWidth, finalHeight, groupRotationDegrees, groupFlipVertical) = accumTransform.MapRectangle(picOffsetX, picOffsetY, picWidth, picHeight);

            var widthPoints = finalWidth / OoxmlUnits.EmusPerPoint;
            var heightPoints = finalHeight / OoxmlUnits.EmusPerPoint;
            var offsetXPoints = finalX / OoxmlUnits.EmusPerPoint;
            var offsetYPoints = finalY / OoxmlUnits.EmusPerPoint;

            // Rotation (a:xfrm/@rot, in 60,000ths of a degree, clockwise) composed with any
            // rotation the ancestor groups apply. A mirroring ancestor reverses the sense of
            // the pic's own rotation (F·R(θ) = R(−θ)·F) and XORs into its vertical flip —
            // MapRectangle's canonical det<0 decomposition is rotation + flipV.
            var ownRotationDegrees = ReadRotationDegrees(xfrm);
            var rotationDegrees = groupRotationDegrees + (groupFlipVertical ? -ownRotationDegrees : ownRotationDegrees);
            var (flipHorizontal, flipVertical) = ReadFlips(xfrm);
            flipVertical ^= groupFlipVertical;

            var (clipToEllipse, clipSubpaths) = BlipReader.ReadPictureClip(spPr, widthPoints, heightPoints);

            // Find the blip (image reference)
            var blipFill = pic.Elements().FirstOrDefault(_ => _.LocalName == "blipFill");
            if (blipFill == null)
            {
                continue;
            }

            var crop = BlipReader.OverOutline(BlipReader.ReadCrop(blipFill), clipSubpaths);

            var blip = blipFill.Descendants().FirstOrDefault(_ => _.LocalName == "blip");
            if (blip == null)
            {
                continue;
            }

            if (blip.AttributeValue("embed") is not { } embed)
            {
                continue;
            }

            // Try to get SVG first, then fall back to regular image
            byte[]? imageData = null;
            string? contentType = null;
            byte[]? rasterFallbackData = null;
            string? rasterFallbackContentType = null;

            var extLst = blip.Elements().FirstOrDefault(_ => _.LocalName == "extLst");
            if (extLst != null)
            {
                foreach (var extEl in extLst.Elements().Where(_ => _.LocalName == "ext"))
                {
                    if (extEl.AttributeValue("uri") == "{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
                    {
                        var svgBlip = extEl.Descendants().FirstOrDefault(_ => _.LocalName == "svgBlip");
                        if (svgBlip != null)
                        {
                            if (svgBlip.AttributeValue("embed") is { } svgEmbed &&
                                hostPart.PartOrNull(svgEmbed) is { } svgPart)
                            {
                                imageData = GetPartBytes(svgPart);
                                contentType = "image/svg+xml";
                            }
                        }
                    }
                }
            }

            // Read the raster blob the blip points to. When SVG is set, this becomes the
            // raster fallback for backends that can't render SVG; otherwise it's the
            // primary imageData.
            if (hostPart.PartOrNull(embed) is ImagePart rasterPart)
            {
                var rasterBytes = GetPartBytes(rasterPart);
                if (rasterBytes.Length > 0)
                {
                    if (imageData == null)
                    {
                        imageData = rasterBytes;
                        contentType = rasterPart.ContentType;
                    }
                    else
                    {
                        rasterFallbackData = rasterBytes;
                        rasterFallbackContentType = rasterPart.ContentType;
                    }
                }
            }

            if (imageData == null || imageData.Length == 0)
            {
                continue;
            }

            var (colorEffect, duotoneColorHex, duotoneLightColorHex) = BlipReader.ReadBlipColorEffect(blip, currentThemeColors);
            var opacity = BlipReader.ReadBlipOpacity(blip);
            var description = ReadImageDescription(pic, drawing);

            if (anchor == null)
            {
                var imageElement = new ImageElement
                {
                    ImageData = imageData,
                    WidthPoints = widthPoints,
                    HeightPoints = heightPoints,
                    ContentType = contentType,
                    Description = description,
                    RotationDegrees = rotationDegrees,
                    FlipHorizontal = flipHorizontal,
                    FlipVertical = flipVertical,
                    Crop = crop,
                    ColorEffect = colorEffect,
                    DuotoneColorHex = duotoneColorHex,
                    DuotoneLightColorHex = duotoneLightColorHex,
                    Opacity = opacity,
                    RasterFallbackData = rasterFallbackData,
                    RasterFallbackContentType = rasterFallbackContentType
                };
                result.Add(imageElement);
                childSources?[imageElement] = pic;
            }
            else
            {
                var floatingImage = ParseAnchoredImageWithOffset(anchor, imageData, widthPoints, heightPoints, contentType, offsetXPoints, offsetYPoints, rotationDegrees, flipHorizontal, flipVertical, crop, rasterFallbackData, rasterFallbackContentType, description, colorEffect, duotoneColorHex, duotoneLightColorHex, clipToEllipse, clipSubpaths, opacity, ReadPictureOutline(spPr));
                result.Add(floatingImage);
                childSources?[floatingImage] = pic;
            }
        }

        return result;
    }

    // Where an anchored drawing is, under captureSources: its run's ordinal, and its place in the run
    // counted as SourceRuns counts — what the children ahead of it take. Read only; nothing is written.
    // An inline picture's drawing is found the same way.
    RunSource? AnchorSource(OpenXmlElement anchor)
    {
        if (runOrdinals == null ||
            anchor.Ancestors<OoxmlRun>().FirstOrDefault() is not { } run ||
            !runOrdinals.TryGetValue(run, out var ordinal))
        {
            return null;
        }

        var position = 0;
        foreach (var child in run.ChildElements)
        {
            if (ReferenceEquals(child, anchor) ||
                child.Descendants().Any(_ => ReferenceEquals(_, anchor)))
            {
                return new RunSource(ordinal, position, true);
            }

            position += SourceRuns.Length(child);
        }

        return null;
    }

    /// <summary>
    /// Parses an anchored image with additional X/Y offset within a group.
    /// </summary>
    FloatingImageElement ParseAnchoredImageWithOffset(DW.Anchor anchor, byte[] imageData, double widthPoints, double heightPoints, string? contentType, double offsetXPoints, double offsetYPoints, double rotationDegrees = 0, bool flipHorizontal = false, bool flipVertical = false, ImageCrop? crop = null, byte[]? rasterFallbackData = null, string? rasterFallbackContentType = null, string? description = null, BlipColorEffect colorEffect = BlipColorEffect.None, string? duotoneColorHex = null, string? duotoneLightColorHex = null, bool clipToEllipse = false, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? clipSubpaths = null, double opacity = 1, ImageOutline? outline = null)
    {
        var positioning = anchor.ParsePositioning(offsetXPoints, offsetYPoints, anchorAlignmentPage);
        var wrap = ParseWrap(anchor);

        return new()
        {
            Source = AnchorSource(anchor),
            Outline = outline,
            ImageData = imageData,
            WidthPoints = widthPoints,
            HeightPoints = heightPoints,
            ContentType = contentType,
            Description = description,
            ColorEffect = colorEffect,
            DuotoneColorHex = duotoneColorHex,
            DuotoneLightColorHex = duotoneLightColorHex,
            Opacity = opacity,
            RelativeHeight = positioning.RelativeHeight,
            LayoutInCell = positioning.LayoutInCell,
            HorizontalPositionPoints = positioning.HorizontalPositionPoints,
            VerticalPositionPoints = positioning.VerticalPositionPoints,
            HorizontalAnchor = positioning.HorizontalAnchor,
            VerticalAnchor = positioning.VerticalAnchor,
            WrapType = wrap.Type,
            WrapTextSide = wrap.Side,
            WrapDistanceLeftPoints = wrap.DistLeft,
            WrapDistanceTopPoints = wrap.DistTop,
            WrapDistanceRightPoints = wrap.DistRight,
            WrapDistanceBottomPoints = wrap.DistBottom,
            BehindText = positioning.BehindText,
            RotationDegrees = rotationDegrees,
            FlipHorizontal = flipHorizontal,
            FlipVertical = flipVertical,
            Crop = crop,
            ClipToEllipse = clipToEllipse,
            ClipSubpaths = clipSubpaths,
            WidthPercent = positioning.WidthPercent,
            WidthRelativeFrom = positioning.WidthRelativeFrom,
            HeightPercent = positioning.HeightPercent,
            HeightRelativeFrom = positioning.HeightRelativeFrom,
            HorizontalPositionPercent = positioning.HorizontalPositionPercent,
            VerticalPositionPercent = positioning.VerticalPositionPercent,
            VerticalStrip = positioning.VerticalStrip,
            RasterFallbackData = rasterFallbackData,
            RasterFallbackContentType = rasterFallbackContentType
        };
    }

    /// <summary>
    /// What text keeps clear of round an anchored drawing, or null for one it does not go round. Whatever the
    /// drawing holds counts alike, a picture, a shape, a group or a chart, in front of the text or behind it:
    /// Word goes by the wrap and not by <c>@behindDoc</c> (Word-probed 2026-12-25).
    /// </summary>
    WrapArea? ReadWrapArea(DW.Anchor anchor)
    {
        var wrap = ParseWrap(anchor);
        if (wrap.Type == WrapType.None)
        {
            return null;
        }

        var positioning = anchor.ParsePositioning(page: anchorAlignmentPage);

        // How the picture, the shape or the whole group is turned
        var transform = anchor.GetFirstChild<A.Graphic>()?.GraphicData?.FirstChild?
            .Elements().FirstOrDefault(_ => _.LocalName is "spPr" or "grpSpPr")?
            .Elements().FirstOrDefault(_ => _.LocalName == "xfrm");
        var (flipHorizontal, flipVertical) = transform == null ? default : ReadFlips(transform);

        return new()
        {
            Wrap = wrap.Type,
            Side = wrap.Side,
            DistanceLeftPoints = wrap.DistLeft,
            DistanceTopPoints = wrap.DistTop,
            DistanceRightPoints = wrap.DistRight,
            DistanceBottomPoints = wrap.DistBottom,
            HorizontalAnchor = positioning.HorizontalAnchor,
            HorizontalPositionPoints = positioning.HorizontalPositionPoints,
            HorizontalPositionPercent = positioning.HorizontalPositionPercent,
            VerticalAnchor = positioning.VerticalAnchor,
            VerticalPositionPoints = positioning.VerticalPositionPoints,
            VerticalPositionPercent = positioning.VerticalPositionPercent,
            VerticalStrip = positioning.VerticalStrip,
            WidthPoints = (anchor.Extent?.Cx?.Value ?? 0) / OoxmlUnits.EmusPerPoint,
            HeightPoints = (anchor.Extent?.Cy?.Value ?? 0) / OoxmlUnits.EmusPerPoint,
            RotationDegrees = transform == null ? 0 : ReadRotationDegrees(transform),
            BoxStaysUnturned = compatibilityMode < 14,
            FlipHorizontal = flipHorizontal,
            FlipVertical = flipVertical,
            Polygon = ReadWrapPolygon(anchor),
            EffectExtent = ReadEffectExtent(anchor)
        };
    }

    // Every line of text beside a float asks its outline where it stands, so one of more corners than Word's
    // own tracing comes to is let go for the box
    const int mostWrapCorners = 1000;

    /// <summary>
    /// The outline a tight or through wrap gives (<c>wp:wrapPolygon</c>), in parts of the drawing: its corners
    /// are in 21600ths of the drawing's size. Null for one without an outline of two corners or more.
    /// </summary>
    static IReadOnlyList<(double X, double Y)>? ReadWrapPolygon(DW.Anchor anchor)
    {
        var polygon = anchor.GetFirstChild<DW.WrapTight>()?.WrapPolygon ??
                      anchor.GetFirstChild<DW.WrapThrough>()?.WrapPolygon;
        if (polygon == null)
        {
            return null;
        }

        var corners = new List<(double X, double Y)>();
        foreach (var child in polygon.ChildElements)
        {
            var (x, y) = child switch
            {
                DW.StartPoint start => (start.X, start.Y),
                DW.LineTo line => (line.X, line.Y),
                _ => (null, null)
            };
            if (x is not {HasValue: true} ||
                y is not {HasValue: true})
            {
                continue;
            }

            if (corners.Count == mostWrapCorners)
            {
                return null;
            }

            corners.Add((x.Value / 21600d, y.Value / 21600d));
        }

        return corners.Count < 2 ? null : corners;
    }

    /// <summary>
    /// Reads the anchor's wrap element (wp:wrapSquare / wrapTight / wrapThrough /
    /// wrapTopAndBottom), its side preference (@wrapText, both sides when absent) and clearance
    /// distances (EMU), which are the anchor's (wp:anchor@distL and the rest): image_wrap_square's picture
    /// declares its 9pt sides there alone, and where the two part Word goes by the anchor (Word 16,
    /// 2026-12-25: 10 and 20pt sides on the anchor against 30 and 3 on the wrap). What the wrap element says
    /// is for an anchor that says nothing.
    /// </summary>
    static (WrapType Type, WrapTextSide Side, double DistLeft, double DistTop, double DistRight, double DistBottom) ParseWrap(DW.Anchor anchor)
    {
        static double Points(UInt32Value? own, UInt32Value? anchorDistance) =>
            (anchorDistance?.Value ?? own?.Value ?? 0) / OoxmlUnits.EmusPerPoint;

        if (anchor.GetFirstChild<DW.WrapSquare>() is { } square)
        {
            return (WrapType.Square,
                ParseWrapTextSide(square.WrapText),
                Points(square.DistanceFromLeft, anchor.DistanceFromLeft),
                Points(square.DistanceFromTop, anchor.DistanceFromTop),
                Points(square.DistanceFromRight, anchor.DistanceFromRight),
                Points(square.DistanceFromBottom, anchor.DistanceFromBottom));
        }

        if (anchor.GetFirstChild<DW.WrapTight>() is { } tight)
        {
            return (WrapType.Tight,
                ParseWrapTextSide(tight.WrapText),
                Points(tight.DistanceFromLeft, anchor.DistanceFromLeft),
                Points(null, anchor.DistanceFromTop),
                Points(tight.DistanceFromRight, anchor.DistanceFromRight),
                Points(null, anchor.DistanceFromBottom));
        }

        if (anchor.GetFirstChild<DW.WrapThrough>() is { } through)
        {
            return (WrapType.Through,
                ParseWrapTextSide(through.WrapText),
                Points(through.DistanceFromLeft, anchor.DistanceFromLeft),
                Points(null, anchor.DistanceFromTop),
                Points(through.DistanceFromRight, anchor.DistanceFromRight),
                Points(null, anchor.DistanceFromBottom));
        }

        if (anchor.GetFirstChild<DW.WrapTopBottom>() is { } topBottom)
        {
            return (WrapType.TopAndBottom,
                WrapTextSide.BothSides,
                0,
                Points(topBottom.DistanceFromTop, anchor.DistanceFromTop),
                0,
                Points(topBottom.DistanceFromBottom, anchor.DistanceFromBottom));
        }

        return (WrapType.None, WrapTextSide.BothSides, 0, 0, 0, 0);
    }

    static WrapTextSide ParseWrapTextSide(EnumValue<DW.WrapTextValues>? wrapText)
    {
        if (wrapText?.Value is not { } value)
        {
            return WrapTextSide.BothSides;
        }

        if (value == DW.WrapTextValues.Left)
        {
            return WrapTextSide.Left;
        }

        if (value == DW.WrapTextValues.Right)
        {
            return WrapTextSide.Right;
        }

        if (value == DW.WrapTextValues.Largest)
        {
            return WrapTextSide.Largest;
        }

        return WrapTextSide.BothSides;
    }
}
