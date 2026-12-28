using A = OfficeOpenXml.Drawing;

/// <summary>
/// Reads what a DrawingML <c>a:blip</c> and its <c>a:blipFill</c> say about a picture beyond the
/// image itself: opacity, the recolour (greyscale, duotone, …), the crop, the tile and the
/// clip. Pure DrawingML, so Word, PowerPoint and the shape parsers share it.
/// </summary>
static class BlipReader
{
    /// <summary>
    /// Reads <c>a:alphaModFix</c> — the blip's constant transparency — as a multiplier on the
    /// picture's alpha, 1 when absent. Word writes <c>@amt</c> as a percentage in thousandths
    /// (<c>50000</c> = 50%), and values above 100% are legal (they amplify a source that is
    /// already translucent), so only the negative case is rejected.
    /// </summary>
    /// <remarks>
    /// Read apart from <see cref="ReadRecolor"/> because the two are separate children of the same blip: a
    /// picture may declare a duotone and a transparency, and a painter has its own means of each.
    /// </remarks>
    public static double ReadBlipOpacity(OpenXmlElement? blip)
    {
        if (blip == null)
        {
            return 1;
        }

        foreach (var child in blip.Elements())
        {
            if (child.LocalName == "alphaModFix" &&
                int.TryParse(child.AttributeValue("amt"), out var amount) &&
                amount >= 0)
            {
                return amount / 100000d;
            }
        }

        return 1;
    }

    /// <summary>
    /// What a blip does to its picture's colours, or null when it leaves them alone:
    /// <c>a:clrChange</c>, <c>a:biLevel</c>, <c>a:grayscl</c>, <c>a:duotone</c> and <c>a:lum</c>, all of
    /// them where it has several (<see cref="ImageRecolor.For"/> says in what order).
    /// </summary>
    public static ImageRecolor? ReadRecolor(OpenXmlElement? blip, ThemeColors? themeColors)
    {
        List<ImageRecolorStep>? steps = null;
        foreach (var child in blip?.ChildElements ?? [])
        {
            if (ReadStep(child, themeColors) is { } step)
            {
                (steps ??= []).Add(step);
            }
        }

        return steps == null ? null : ImageRecolor.For(steps);
    }

    static ImageRecolorStep? ReadStep(OpenXmlElement child, ThemeColors? themeColors)
    {
        switch (child.LocalName)
        {
            case "clrChange":
                if (Colors(child, themeColors, "clrFrom").FirstOrDefault() is not { } from ||
                    Colors(child, themeColors, "clrTo").FirstOrDefault() is not { } to)
                {
                    return null;
                }

                return new ImageColorChange(from, to, child.AttributeValue("useA") is not ("0" or "false"));
            case "biLevel":
                if (ReadPercentage(child, "thresh") is { } threshold)
                {
                    return new ImageBlackAndWhite(threshold);
                }

                return null;
            case "grayscl":
                return ImageColorMatrix.Grayscale;
            case "duotone":
                // Exactly two colours: luminance maps onto a ramp from the FIRST (shadow end) to the
                // SECOND (highlight end). Word's Recolor gallery emits (darkColor, white); letters/02's
                // frame instead pairs prstClr black with a tinted accent. A colour that cannot be read
                // still takes its place, and leaves that end of the ramp at its natural one.
                var colors = Colors(child, themeColors).ToList();
                return ImageColorMatrix.Duotone(colors.ElementAtOrDefault(0), colors.ElementAtOrDefault(1));
            case "lum":
                return ImageColorMatrix.Brightness(ReadPercentage(child, "bright") ?? 0, ReadPercentage(child, "contrast") ?? 0);
            default:
                return null;
        }
    }

    // The colours an element holds, or those its child of a given name does, each with its a:alpha; null
    // for one that is not read.
    static IEnumerable<string?> Colors(OpenXmlElement element, ThemeColors? themeColors, string? within = null)
    {
        var holder = within == null ? element : element.ChildElements.FirstOrDefault(_ => _.LocalName == within);
        foreach (var color in holder?.ChildElements ?? [])
        {
            var hex = color switch
            {
                A.RgbColorModelHex {Val.HasValue: true} rgb => ShapeParser.ApplyLiteralColorTransforms(rgb.Val.Value!, rgb),
                A.SchemeColor {Val.HasValue: true} scheme => themeColors?.ResolveColor(((IEnumValue) scheme.Val.Value).Value, ShapeParser.ExtractColorTransforms(scheme)),
                A.SystemColor {LastColor.HasValue: true} system => ShapeParser.ApplyLiteralColorTransforms(system.LastColor.Value!, system),
                A.PresetColor {Val.HasValue: true} preset when PresetColors.Hex(((IEnumValue) preset.Val.Value).Value) is { } named => ShapeParser.ApplyLiteralColorTransforms(named, preset),
                _ => null
            };
            yield return hex?.WithOpacity(ReadAlpha(color));
        }
    }

    static double ReadAlpha(OpenXmlElement color) =>
        color.ChildElements.FirstOrDefault(_ => _.LocalName == "alpha") is { } alpha
            ? ReadPercentage(alpha, "val") ?? 1
            : 1;

    /// <summary>
    /// The soft edges (<c>a:softEdge</c>) and blur (<c>a:blur</c>) of the effect list in a picture's or a
    /// shape's properties, or null when it has neither. A radius of nothing is none: dappled and savon write one.
    /// </summary>
    public static ImageSoftening? ReadSoftening(OpenXmlElement? shapeProperties)
    {
        var effects = shapeProperties?.ChildElements.FirstOrDefault(_ => _.LocalName == "effectLst");
        if (effects == null)
        {
            return null;
        }

        var blur = effects.ChildElements.FirstOrDefault(_ => _.LocalName == "blur");
        var softening = new ImageSoftening(
            Radius(effects.ChildElements.FirstOrDefault(_ => _.LocalName == "softEdge")),
            Radius(blur),
            blur?.AttributeValue("grow") is not ("0" or "false"));
        return softening is {EdgePoints: 0, BlurPoints: 0} ? null : softening;

        static double Radius(OpenXmlElement? effect) =>
            long.TryParse(effect?.AttributeValue("rad"), NumberStyles.None, CultureInfo.InvariantCulture, out var radius)
                ? radius / OoxmlUnits.EmusPerPoint
                : 0;
    }

    /// <summary>
    /// The outer shadow (<c>a:outerShdw</c>) of the effect list in a picture's or a shape's properties, or null
    /// when it has none, one that lies wholly under it, or one thrown in perspective, which is not drawn.
    /// </summary>
    public static DrawingShadow? ReadShadow(OpenXmlElement? shapeProperties, ThemeColors? themeColors)
    {
        if (shapeProperties?.ChildElements.FirstOrDefault(_ => _.LocalName == "effectLst")?
                .ChildElements.FirstOrDefault(_ => _.LocalName == "outerShdw") is not { } shadow)
        {
            return null;
        }

        var distance = Number("dist") / OoxmlUnits.EmusPerPoint;
        var blur = Number("blurRad") / OoxmlUnits.EmusPerPoint;
        var (scaleX, scaleY) = (Number("sx", 100000) / 100000d, Number("sy", 100000) / 100000d);
        if (distance == 0 && blur == 0 && scaleX <= 1 && scaleY <= 1 ||
            scaleX <= 0 ||
            scaleY <= 0 ||
            Number("kx") != 0 ||
            Number("ky") != 0)
        {
            return null;
        }

        // Black where it names no colour that is read
        var color = Colors(shadow, themeColors).FirstOrDefault() ?? "000000";
        var opacity = shadow.FirstChild is { } named ? ReadAlpha(named) : 1;
        var (down, across) = Math.SinCos(Number("dir") / 60000d * Math.PI / 180);
        var held = shadow.AttributeValue("algn") ?? "b";
        return new(distance * across, distance * down, color[^6..], opacity, blur)
        {
            ScaleX = scaleX,
            ScaleY = scaleY,
            Held = (
                held is "tl" or "l" or "bl" ? 0 : held is "tr" or "r" or "br" ? 1 : 0.5,
                held is "tl" or "t" or "tr" ? 0 : held is "bl" or "b" or "br" ? 1 : 0.5),
            Turns = shadow.AttributeValue("rotWithShape") is not ("0" or "false")
        };

        long Number(string name, long otherwise = 0) =>
            long.TryParse(shadow.AttributeValue(name), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value) ? value : otherwise;
    }

    // A ST_Percentage in 1000ths of a percent, as a fraction.
    static double? ReadPercentage(OpenXmlElement element, string attributeName) =>
        int.TryParse(element.AttributeValue(attributeName), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value)
            ? value / 100000d
            : null;

    /// <summary>
    /// The part of a blip fill's picture that shows in its box. Two rectangles decide it, both in
    /// 1000ths of a percent per edge: <c>a:srcRect</c> picks the part of the picture that is used
    /// (positive trims, negative pads), and <c>a:stretch/a:fillRect</c> says where that part is
    /// stretched to, as insets from the box's own edges (positive inside it, negative beyond it —
    /// which is how Word stores a picture zoomed inside a shape: newsletters/03's banner photos
    /// reach a third of the box's width past its left edge and half past its right, and the box
    /// shows the middle of them). The two fold into one crop of the picture.
    /// </summary>
    public static ImageCrop? ReadCrop(OpenXmlElement blipFill)
    {
        var source = ReadEdges(blipFill.Elements().FirstOrDefault(_ => _.LocalName == "srcRect"));
        var fill = ReadEdges(blipFill.Elements().FirstOrDefault(_ => _.LocalName == "stretch")?.Elements().FirstOrDefault(_ => _.LocalName == "fillRect"));

        return Fold(source, fill);

        static (double Left, double Top, double Right, double Bottom) ReadEdges(OpenXmlElement? element)
        {
            if (element == null)
            {
                return default;
            }

            return (ReadFraction(element, "l"), ReadFraction(element, "t"), ReadFraction(element, "r"), ReadFraction(element, "b"));
        }

        static double ReadFraction(OpenXmlElement element, string attributeName)
        {
            if (element.AttributeValue(attributeName) is { } value &&
                long.TryParse(value, out var thousandthsOfPercent))
            {
                // Negative values are padding (the image shrinks inside its frame) and are as
                // common as positive crops in Word's icon templates; the -10 floor only guards
                // against degenerate markup.
                return Math.Clamp(thousandthsOfPercent / 100000.0, -10, 1);
            }

            return 0;
        }
    }

    // The used part of the picture (source) spans a rectangle (both insets, of the picture and of the box),
    // and the box sees the stretch of it between the box's own edges.
    static ImageCrop? Fold((double Left, double Top, double Right, double Bottom) source, (double Left, double Top, double Right, double Bottom) rectangle)
    {
        var (left, right) = Along(source.Left, source.Right, rectangle.Left, rectangle.Right);
        var (top, bottom) = Along(source.Top, source.Bottom, rectangle.Top, rectangle.Bottom);
        var crop = new ImageCrop
        {
            Left = left,
            Top = top,
            Right = right,
            Bottom = bottom
        };

        if (crop.IsCropped)
        {
            return crop;
        }

        return null;

        static (double Near, double Far) Along(double sourceNear, double sourceFar, double near, double far)
        {
            var span = 1 - near - far;
            if (span <= 0 ||
                (near == 0 &&
                 far == 0))
            {
                return (sourceNear, sourceFar);
            }

            var sourceSpan = 1 - sourceNear - sourceFar;
            return (sourceNear - near / span * sourceSpan, sourceFar - far / span * sourceSpan);
        }
    }

    /// <summary>
    /// The crop of a picture cut to these contours. Office runs it over their bounds and not over the
    /// shape's box: PowerPoint 16, Word 16 and Excel 16 alike, for a picture and for a shape filled with
    /// one, of outlines that fill a corner or the middle of their box (2026-12-24).
    /// </summary>
    public static ImageCrop? OverOutline(ImageCrop? crop, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contours)
    {
        var insets = Insets(contours);
        if (insets == default)
        {
            return crop;
        }

        var source = crop ?? ImageCrop.None;
        return Fold((source.Left, source.Top, source.Right, source.Bottom), insets);
    }

    /// <summary>
    /// The tile of a shape of these contours, which is aligned in their bounds as a stretched picture runs
    /// over them, for the painters, which align it in the shape's box, here of this size.
    /// </summary>
    public static ImageTile? OverOutline(ImageTile? tile, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contours, double widthPoints, double heightPoints)
    {
        var (left, top, right, bottom) = Insets(contours);
        if (tile == null)
        {
            return null;
        }

        var (boxX, boxY) = tile.Origin(widthPoints, heightPoints);
        var (outlineX, outlineY) = tile.Origin((1 - left - right) * widthPoints, (1 - top - bottom) * heightPoints);
        return tile with
        {
            OffsetXPoints = tile.OffsetXPoints + left * widthPoints + outlineX - boxX,
            OffsetYPoints = tile.OffsetYPoints + top * heightPoints + outlineY - boxY
        };
    }

    // How far the contours' bounds stand in from the sides of the box, as parts of it. The chords of a curve
    // fall a hair short of it, which is no inset.
    static (double Left, double Top, double Right, double Bottom) Insets(IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contours)
    {
        const double hair = 0.0005;
        double left = double.MaxValue, top = double.MaxValue, right = double.MinValue, bottom = double.MinValue;
        foreach (var contour in contours ?? [])
        {
            foreach (var (x, y) in contour)
            {
                left = Math.Min(left, x);
                top = Math.Min(top, y);
                right = Math.Max(right, x);
                bottom = Math.Max(bottom, y);
            }
        }

        if (right - left < hair ||
            bottom - top < hair)
        {
            return default;
        }

        return (Inset(left), Inset(top), Inset(1 - right), Inset(1 - bottom));

        static double Inset(double value) =>
            Math.Abs(value) < hair ? 0 : value;
    }

    /// <summary>
    /// A blip fill's <c>a:tile</c>: the picture repeats across its shape at its own size rather than
    /// stretching over it. The tile is the picture's pixels at the resolution the fill names
    /// (<c>a:blipFill/@dpi</c>) or, when that is absent or zero, the resolution the picture's own file
    /// declares, scaled by the tile's <c>sx</c>/<c>sy</c>. Null for a stretched fill, a tile with no
    /// extent, and a picture whose header gives no size (a vector format).
    /// </summary>
    public static ImageTile? ReadTile(OpenXmlElement blipFill, byte[]? imageData)
    {
        var tile = blipFill.Elements().FirstOrDefault(_ => _.LocalName == "tile");
        if (tile == null ||
            imageData == null ||
            !ImageHeader.TryRead(imageData, out var pixelWidth, out var pixelHeight, out var dpiX, out var dpiY))
        {
            return null;
        }

        if (blipFill.AttributeValue("dpi") is { } declared &&
            double.TryParse(declared, NumberStyles.Float, CultureInfo.InvariantCulture, out var dpi) &&
            dpi > 0)
        {
            dpiX = dpi;
            dpiY = dpi;
        }

        var width = pixelWidth * 72.0 / dpiX * Scale("sx");
        var height = pixelHeight * 72.0 / dpiY * Scale("sy");
        if (width <= 0 || height <= 0)
        {
            return null;
        }

        var alignment = tile.AttributeValue("algn") switch
        {
            "t" => ImageTileAlignment.Top,
            "tr" => ImageTileAlignment.TopRight,
            "l" => ImageTileAlignment.Left,
            "ctr" => ImageTileAlignment.Center,
            "r" => ImageTileAlignment.Right,
            "bl" => ImageTileAlignment.BottomLeft,
            "b" => ImageTileAlignment.Bottom,
            "br" => ImageTileAlignment.BottomRight,
            _ => ImageTileAlignment.TopLeft
        };
        return new(width, height, Offset("tx"), Offset("ty"), alignment);

        // sx and sy are 1000ths of a percent; absent, the tile is the picture's own size.
        double Scale(string attributeName)
        {
            if (tile.AttributeValue(attributeName) is { } value &&
                long.TryParse(value, out var thousandthsOfPercent))
            {
                return thousandthsOfPercent / 100000.0;
            }

            return 1;
        }

        double Offset(string attributeName)
        {
            if (tile.AttributeValue(attributeName) is { } value &&
                long.TryParse(value, out var emu))
            {
                return emu / OoxmlUnits.EmusPerPoint;
            }

            return 0;
        }
    }

    // pic:spPr geometry = Word's picture-style crop shape, floating or inline alike: an ellipse makes
    // the round photo (brochures/03 has one of each), a custGeom an arbitrary crop. Rect (the
    // default) is no crop. The size is the picture's own in points, which a curved crop is flattened to
    // (ShapeParser.ExtractSubpaths). The layers are those of an outline that is more than one plain path, which
    // is all the subpaths say (FloatingImageElement.ClipLayers).
    public static (bool ClipToEllipse, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? ClipSubpaths, IReadOnlyList<ShapeLayer>? ClipLayers) ReadPictureClip(OpenXmlElement? spPr, double widthPoints, double heightPoints)
    {
        if (spPr == null)
        {
            return (false, null, null);
        }

        var preset = spPr.Elements().FirstOrDefault(_ => _.LocalName == "prstGeom")
            ?.GetAttributes().AttributeValue("prst");

        // Which hold nothing of the picture, and leave its line
        if (preset is "line" or "straightConnector1")
        {
            IReadOnlyList<IReadOnlyList<(double X, double Y)>> diagonal = [[(0, 0), (1, 1)]];
            return (false, diagonal, [new(diagonal, Filled: false, Stroked: true, Open: true)]);
        }

        return (
            preset == "ellipse",
            ShapeParser.ExtractSubpaths(spPr, widthPoints, heightPoints) ??
            PresetShapeGeometry.TryBuild(spPr.GetFirstChild<A.PresetGeometry>(), widthPoints, heightPoints),
            ShapeParser.Layers(spPr, widthPoints, heightPoints) is { } layers and not ([] or [{Filled: true, Stroked: true, Open: false, Shade: 0, LineCentred: false}])
                ? layers
                : null);
    }
}
