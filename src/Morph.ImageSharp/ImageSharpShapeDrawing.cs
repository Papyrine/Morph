/// <summary>
/// Shape-drawing primitives shared by <see cref="ImageSharpPainter"/>: group-shape colour, contour
/// and picture drawing, custGeom/preset paths and the shape rotation transform.
/// </summary>
static class ImageSharpShapeDrawing
{
    internal static Color ParseColor(string hex, double alpha)
    {
        var color = ImageSharpRenderContext.ParseColor(hex);
        var clamped = Math.Clamp(alpha, 0, 1);
        if (clamped >= 1)
        {
            return color;
        }

        var pixel = color.ToPixel<Rgba32>();
        pixel.A = (byte) Math.Round(clamped * 255);
        return Color.FromPixel(pixel);
    }

    /// <summary>
    /// A pen for an outline: its corners, its ends, and its preset dash (<c>a:prstDash</c>), which ImageSharp takes
    /// as the format declares it, in multiples of the stroke's width, and which ends each dash flat.
    /// </summary>
    internal static Pen Pen(Color color, float width, StrokeJoin join, IReadOnlyList<double>? dash = null, LineCap cap = LineCap.Butt)
    {
        // A dash of no length is a dot where the cap is round (LineDashReader), and ImageSharp draws none
        const float dot = 0.01f;
        var isDashed = dash is {Count: >= 2} && width > 0;
        var strokeOptions = new StrokeOptions
        {
            LineCap = isDashed && cap != LineCap.Round ? LineCap.Butt : cap,

            // Past its limit a mitre is a bevel, which is MiterRevert here; plain Miter would square the
            // spike off instead
            LineJoin = join.Kind switch
            {
                StrokeJoinKind.Round => LineJoin.Round,
                StrokeJoinKind.Bevel => LineJoin.Bevel,
                _ => LineJoin.MiterRevert
            }
        };
        if (join.Kind == StrokeJoinKind.Miter)
        {
            strokeOptions.MiterLimit = join.Limit;
        }

        return isDashed
            ? new PatternPen(new(color, width, [.. dash!.Select(_ => Math.Max(dot, (float) _))])
            {
                StrokeOptions = strokeOptions
            })
            : new SolidPen(new PenOptions(color, width)
            {
                StrokeOptions = strokeOptions
            });
    }

    /// <summary>
    /// The shape's <see cref="GroupShape.Subpaths"/> contours scaled into the given box with the
    /// flip flags applied, or null for primitive-geometry shapes. Multiple contours combine into a
    /// <see cref="ComplexPolygon"/>, whose even-odd intersection keeps ring shapes (frame) hollow.
    /// <paramref name="close"/> false builds each contour as an open path — the stroke of an
    /// <see cref="GroupShape.OpenOutline"/>.
    /// </summary>
    internal static IPath? BuildGroupShapePath(GroupShape shape, float x, float y, float width, float height, bool close = true)
    {
        if (shape.Subpaths == null)
        {
            return null;
        }

        var polygons = new List<IPath>();
        foreach (var contour in shape.Subpaths)
        {
            if (contour.Count < (close ? 3 : 2))
            {
                continue;
            }

            var points = new PointF[contour.Count];
            for (var index = 0; index < contour.Count; index++)
            {
                var (pointX, pointY) = contour[index];
                var unitX = shape.FlipHorizontal ? 1 - pointX : pointX;
                var unitY = shape.FlipVertical ? 1 - pointY : pointY;
                points[index] = new(x + (float) unitX * width, y + (float) unitY * height);
            }

            polygons.Add(close ? new Polygon(new LinearLineSegment(points)) : new SixLabors.ImageSharp.Drawing.Path(new LinearLineSegment(points)));
        }

        return polygons.Count switch
        {
            0 => null,
            1 => polygons[0],
            _ => new ComplexPolygon(polygons.ToArray())
        };
    }

    /// <summary>
    /// Draws a group's <c>pic:pic</c> into its child rectangle. <paramref name="clip"/> is the
    /// shape's path when Word crops the picture to something other than its bounding box (the
    /// circular photos on menu templates), null for a plain <c>rect</c> picture.
    /// </summary>
    internal static void RenderGroupPicture(ImageSharpRenderContext context, DrawingCanvas pageCanvas, GroupShape shape, float x, float y, float width, float height, IPath? clip, bool turned)
    {
        // An SVG picture is rasterised from the drawing the core reader made of it; one the reader
        // gave up falls back to the raster the parser kept from the primary <a:blip>, as does
        // nothing at all when there is neither.
        var vector = SvgDrawing.For(shape.ImageData, shape.ImageContentType);
        var imageBytes = shape.ImageContentType == "image/svg+xml"
            ? shape.ImageRasterFallbackData
            : shape.ImageData;
        if (vector == null &&
            imageBytes == null)
        {
            return;
        }

        var img = vector != null
            ? context.GetVectorImage(vector, (int) width, (int) height, shape.ImageCrop, shape.ImageRecolor, rotationDegrees: 0, opacity: shape.ImageOpacity)
            : context.GetProcessedImage(imageBytes!, (int) width, (int) height, shape.ImageCrop, shape.ImageRecolor, rotationDegrees: 0, opacity: shape.ImageOpacity);
        if (img == null)
        {
            return;
        }

        // DrawingCanvas.Apply doesn't honour a pushed canvas rotation, so under a turned canvas an
        // ellipse-clipped photo would sit unrotated. DrawImage does honour it, so draw a standalone
        // pre-clipped bitmap instead: the pushed transform then rotates the circle into place. (A
        // rect picture already goes through DrawImage below and rotates for free.)
        if (turned &&
            clip != null)
        {
            var clipped = vector != null || shape.ImageRecolor != null || shape.ImageOpacity < 1
                ? context.GetClippedImage(img, contours: null, flipHorizontal: false, flipVertical: false)
                : context.GetEllipseClippedImage(imageBytes!, (int) width, (int) height, shape.ImageCrop);
            if (clipped != null)
            {
                pageCanvas.DrawImage(clipped, new((int) x, (int) y));
            }

            return;
        }

        if (clip == null)
        {
            pageCanvas.DrawImage(img, new((int) x, (int) y));
            return;
        }

        // Apply() masks its inner context to the path and rebases coordinates on the path's
        // bounding box — which is exactly this picture's rectangle, hence the (0, 0) origin. It
        // defers the draw to canvas-replay time, so the source has to outlive this call: the
        // context's image cache holds it until the whole document is rendered.
        pageCanvas.Apply(clip, _ => _.DrawImage(img, new Point(0, 0), 1f));
    }

    /// <summary>The preset rect/ellipse as an unrotated path (the painter turns the canvas about the box's
    /// centre).</summary>
    internal static IPath BuildPresetPath(FloatingShapeElement shape, float x, float y, float width, float height)
    {
        if (shape.Preset == PresetShape.Ellipse)
        {
            return new EllipsePolygon(x + width / 2, y + height / 2, width, height);
        }

        return new RectanglePolygon(x, y, width, height);
    }

    internal static IPath BuildPath(FloatingShapeElement shape, float x, float y, float width, float height, bool close = true)
    {
        var rotRad = (float) (shape.RotationDegrees * Math.PI / 180.0);
        var cos = (float) Math.Cos(rotRad);
        var sin = (float) Math.Sin(rotRad);
        var halfW = width / 2f;
        var halfH = height / 2f;

        var builder = new PathBuilder();
        foreach (var contour in shape.Subpaths!)
        {
            var transformed = new PointF[contour.Count];
            for (var i = 0; i < contour.Count; i++)
            {
                var (px, py) = contour[i];
                var ux = shape.FlipHorizontal ? 1 - px : px;
                var uy = shape.FlipVertical ? 1 - py : py;
                // Local coords with the bbox center at origin.
                var lx = (float) (ux * width) - halfW;
                var ly = (float) (uy * height) - halfH;
                // Rotate clockwise (image-space y-down): standard 2D rotation matrix.
                var rx = lx * cos - ly * sin;
                var ry = lx * sin + ly * cos;
                transformed[i] = new(x + halfW + rx, y + halfH + ry);
            }

            // Each contour is its own closed figure so disjoint pieces and holes stay separate
            // instead of being fused into one polygon by connector lines.
            builder.AddLines(transformed);
            // Two points are a line, whose ends would be corners if it went back.
            if (close &&
                transformed.Length > 2)
            {
                builder.CloseFigure();
            }
            else
            {
                builder.StartFigure();
            }
        }

        return builder.Build();
    }
}
