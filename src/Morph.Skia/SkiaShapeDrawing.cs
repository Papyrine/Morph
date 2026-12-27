/// <summary>
/// Shape-drawing primitives shared by <see cref="SkiaPainter"/>: group-shape colour, contour and
/// picture drawing, and custGeom polygon paths.
/// </summary>
static class SkiaShapeDrawing
{
    internal static SKColor ParseColor(string hex, double alpha) =>
        SkiaRenderContext.ParseColor(hex)
            .WithAlpha((byte) Math.Round(Math.Clamp(alpha, 0, 1) * 255));

    /// <summary>Has a stroke go round its corners as that join does.</summary>
    internal static void Join(SKPaint paint, StrokeJoin join)
    {
        paint.StrokeJoin = join.Kind switch
        {
            StrokeJoinKind.Round => SKStrokeJoin.Round,
            StrokeJoinKind.Bevel => SKStrokeJoin.Bevel,
            _ => SKStrokeJoin.Miter
        };
        if (join.Kind == StrokeJoinKind.Miter)
        {
            paint.StrokeMiter = (float) join.Limit;
        }
    }

    /// <summary>
    /// The shape's <see cref="GroupShape.Subpaths"/> contours scaled into <paramref name="rect"/>
    /// with the flip flags applied, or null for primitive-geometry shapes. Even-odd fill keeps
    /// ring shapes (frame) hollow. <paramref name="close"/> false leaves each contour open — the
    /// stroke of an <see cref="GroupShape.OpenOutline"/>.
    /// </summary>
    internal static SKPath? BuildGroupShapePath(GroupShape shape, SKRect rect, bool close = true)
    {
        if (shape.Subpaths == null)
        {
            return null;
        }

        var path = new SKPath
        {
            FillType = SKPathFillType.EvenOdd
        };
        foreach (var contour in shape.Subpaths)
        {
            if (contour.Count < (close ? 3 : 2))
            {
                continue;
            }

            for (var index = 0; index < contour.Count; index++)
            {
                var (pointX, pointY) = contour[index];
                var unitX = shape.FlipHorizontal ? 1 - pointX : pointX;
                var unitY = shape.FlipVertical ? 1 - pointY : pointY;
                var localX = rect.Left + (float) unitX * rect.Width;
                var localY = rect.Top + (float) unitY * rect.Height;
                if (index == 0)
                {
                    path.MoveTo(localX, localY);
                }
                else
                {
                    path.LineTo(localX, localY);
                }
            }

            if (close)
            {
                path.Close();
            }
        }

        return path;
    }

    internal static void DrawGeometry(SKCanvas canvas, SKRect rect, bool isEllipse, SKPaint paint)
    {
        if (isEllipse)
        {
            canvas.DrawOval(rect.MidX, rect.MidY, rect.Width / 2, rect.Height / 2, paint);
        }
        else
        {
            canvas.DrawRect(rect, paint);
        }
    }

    /// <summary>
    /// Draws a group's <c>pic:pic</c> into its child rectangle through the SVG/crop/ellipse-clip
    /// path, so a group's picture members render identically wherever the group is painted.
    /// </summary>
    internal static void RenderGroupPicture(SkiaRenderContext context, SKCanvas canvas, GroupShape shape, SKRect destRect, bool clipToEllipse)
    {
        var imageData = shape.ImageData!;

        canvas.Save();
        if (clipToEllipse)
        {
            // Word crops the picture to its pic:spPr geometry — the circular photos on menu
            // templates.
            using var clip = new SKPath();
            clip.AddOval(destRect);
            canvas.ClipPath(clip, antialias: true);
        }

        var crop = shape.ImageCrop is {IsCropped: true} cropped ? cropped : null;
        using var paint = SkiaImageEffects.Paint(shape.ImageRecolor, shape.ImageOpacity);

        if (shape.ImageRecolor is {NeedsPixels: true} &&
            SvgDrawing.For(imageData, shape.ImageContentType) is { } drawing)
        {
            // Not for the paint of a bitmap: the drawing's own colours take it.
            SkiaVectorDrawing.Draw(canvas, drawing, destRect, crop, shape.ImageRecolor, shape.ImageOpacity);
        }
        else if (shape.ImageContentType == "image/svg+xml")
        {
            // Padding (negative srcRect) shrinks the picture into Expand's sub-rectangle; the SVG
            // rasterizer's own crop math only handles positive source cropping.
            var svgCrop = crop is {HasPadding: true} ? null : crop;
            var svgBox = crop is {HasPadding: true}
                ? crop.Expand(destRect.Left, destRect.Top, destRect.Width, destRect.Height)
                : (destRect.Left, destRect.Top, destRect.Width, destRect.Height);

            // A crop moves the source origin off the picture's CullRect corner, so the rasterizer
            // has to translate that corner to the bitmap origin — which is what originAdjusted does.
            // Uncropped, the icons' CullRect already starts at 0 and the two agree.
            var bitmap = context.GetSvgRaster(imageData, (float) svgBox.Width, (float) svgBox.Height, svgCrop, originAdjusted: svgCrop != null);
            if (bitmap != null)
            {
                canvas.DrawBitmap(bitmap, (float) svgBox.X, (float) svgBox.Y, paint);
            }
            else if (shape.ImageRasterFallbackData is { } fallback &&
                     context.GetBitmap(fallback, shape.ImageRecolor) is { } raster)
            {
                DrawCropped(canvas, raster, destRect, crop, paint);
            }
        }
        else if (context.GetBitmap(imageData, shape.ImageRecolor) is { } skImage)
        {
            DrawCropped(canvas, skImage, destRect, crop, paint);
        }

        canvas.Restore();
    }

    /// <summary>
    /// Draws a decoded bitmap into <paramref name="destRect"/> through an <c>a:srcRect</c>
    /// <paramref name="crop"/>. A positive crop selects a sub-rectangle of the source and stretches it
    /// over the whole box; a negative one (padding) shrinks the picture into the sub-rectangle
    /// <see cref="ImageCrop.Expand"/> computes and clips it to the box, since Skia cannot sample outside
    /// the source. A null or all-zero crop is the plain stretch. Shared by the group-picture path and the
    /// layout engine's <c>PlacedImage</c> painter so a cropped picture draws the same either way.
    /// An optional <paramref name="paint"/> carries the picture's colour filter (Word's Recolor
    /// transforms); null draws the pixels untouched.
    /// </summary>
    internal static void DrawCropped(SKCanvas canvas, SKBitmap image, SKRect destRect, ImageCrop? crop, SKPaint? paint = null)
    {
        using var picture = SKImage.FromBitmap(image);
        var whole = SKRect.Create(image.Width, image.Height);
        if (crop is {HasPadding: true})
        {
            var (paddedX, paddedY, paddedWidth, paddedHeight) = crop.Expand(destRect.Left, destRect.Top, destRect.Width, destRect.Height);
            canvas.Save();
            canvas.ClipRect(destRect);
            canvas.DrawImage(picture, whole, new((float) paddedX, (float) paddedY, (float) (paddedX + paddedWidth), (float) (paddedY + paddedHeight)), Sampling, paint);
            canvas.Restore();
            return;
        }

        if (crop is {IsCropped: true})
        {
            var source = new SKRect(
                (float) (crop.Left * image.Width),
                (float) (crop.Top * image.Height),
                (float) ((1 - crop.Right) * image.Width),
                (float) ((1 - crop.Bottom) * image.Height));
            canvas.DrawImage(picture, source, destRect, Sampling, paint);
            return;
        }

        canvas.DrawImage(picture, whole, destRect, Sampling, paint);
    }

    /// <summary>
    /// How a picture is resampled to the box it is drawn in: linearly between mipmap levels, so a photo
    /// drawn at a fraction of its size is averaged as Word and PowerPoint average it. DrawBitmap without a
    /// paint sampled the nearest pixel, and sketchlines' 4x-downscaled field came out with half again
    /// the pixel-to-pixel contrast of PowerPoint's (41.8 against 27.4 mean step, where ImageSharp's
    /// resampler gave 27.5).
    /// </summary>
    internal static SKSamplingOptions Sampling { get; } = new(SKFilterMode.Linear, SKMipmapMode.Linear);

    internal static SKPath BuildPolygonPath(FloatingShapeElement shape, float x, float y, float width, float height)
    {
        // Each sub-path is its own contour, closed unless the outline is open (a fill closes it
        // anyway). Winding (nonzero) matches DrawingML's default custGeom fill, so oppositely-wound
        // nested contours read as holes instead of being fused into one polygon by connector lines.
        var path = new SKPath
        {
            FillType = shape.EvenOdd ? SKPathFillType.EvenOdd : SKPathFillType.Winding
        };
        foreach (var contour in shape.Subpaths!)
        {
            for (var i = 0; i < contour.Count; i++)
            {
                var (px, py) = contour[i];
                // Apply flips around the unit-square center, then scale into the bounding box.
                var ux = shape.FlipHorizontal ? 1 - px : px;
                var uy = shape.FlipVertical ? 1 - py : py;
                var localX = (float) (ux * width);
                var localY = (float) (uy * height);
                if (i == 0)
                {
                    path.MoveTo(localX, localY);
                }
                else
                {
                    path.LineTo(localX, localY);
                }
            }

            // Two points are a line, whose ends would be corners if it went back
            if (!shape.OpenOutline &&
                contour.Count > 2)
            {
                path.Close();
            }
        }

        // Translate so (0,0) sits at the bbox top-left, then rotate around the bbox center.
        var matrix = SKMatrix.CreateTranslation(x, y);
        if (shape.RotationDegrees != 0)
        {
            matrix = SKMatrix.Concat(
                matrix,
                SKMatrix.CreateRotationDegrees((float) shape.RotationDegrees, width / 2, height / 2));
        }

        path.Transform(matrix);
        return path;
    }
}
