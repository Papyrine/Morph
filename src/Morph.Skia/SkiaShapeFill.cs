using System.Numerics;
using System.Runtime.InteropServices;

/// <summary>
/// The fills of a shape that are more than a colour: a gradient where <see cref="GradientPlacement"/> puts
/// it, and a pattern, each a shader.
/// </summary>
static class SkiaShapeFill
{
    /// <summary>
    /// The shader of a gradient of one piece. A fan is drawn by <see cref="DrawFan"/>. The caller disposes it.
    /// </summary>
    public static SKShader Shader(PlacedGradient gradient)
    {
        SKColor[] colors = [.. gradient.Stops.Select(_ => SkiaShapeDrawing.ParseColor(_.ColorHex, _.Alpha))];
        float[] positions = [.. gradient.Stops.Select(_ => (float) _.Position)];
        if (gradient is PlacedRadialGradient radial)
        {
            return SKShader.CreateTwoPointConicalGradient(
                Point(radial.Focus),
                0,
                Point(radial.Centre),
                (float) radial.Radius,
                colors,
                positions,
                SKShaderTileMode.Clamp,
                Matrix(radial.Shape));
        }

        var linear = (PlacedLinearGradient) gradient;
        return Linear(linear.Start, linear.End, colors, positions);
    }

    /// <summary>
    /// The shader of a pattern, its cells laid from the page's corner. The caller disposes it.
    /// </summary>
    public static SKShader Shader(PatternFill pattern, double pixelsPerPoint)
    {
        var (size, pixels) = PatternTile.Render(pattern, pixelsPerPoint);
        using var bitmap = new SKBitmap(new(size, size, SKColorType.Rgba8888, SKAlphaType.Unpremul));
        Marshal.Copy(pixels, 0, bitmap.GetPixels(), pixels.Length);
        bitmap.NotifyPixelsChanged();
        return SKShader.CreateBitmap(bitmap, SKShaderTileMode.Repeat, SKShaderTileMode.Repeat);
    }

    /// <summary>
    /// A fan's pieces inside the outline. The outline's edge is smoothed and the pieces' are not, so each
    /// pixel is of the one piece its middle is in and no seam shows between two.
    /// </summary>
    public static void DrawFan(SKCanvas canvas, SKPath outline, PlacedFanGradient gradient)
    {
        canvas.Save();
        canvas.ClipPath(outline, antialias: true);
        DrawPieces(canvas, gradient);
        canvas.Restore();
    }

    /// <summary>A fan's pieces, all of each.</summary>
    public static void DrawPieces(SKCanvas canvas, PlacedFanGradient gradient)
    {
        SKColor[] colors = [.. gradient.Stops.Select(_ => SkiaShapeDrawing.ParseColor(_.ColorHex, _.Alpha))];
        float[] positions = [.. gradient.Stops.Select(_ => (float) _.Position)];
        foreach (var piece in gradient.Pieces)
        {
            using var shader = Linear(piece.Start, piece.End, colors, positions);
            using var paint = new SKPaint();
            paint.Shader = shader;
            paint.Style = SKPaintStyle.Fill;
            paint.IsAntialias = false;
            using var path = new SKPath();
            path.AddPoly([.. piece.Outline.Select(Point)]);
            canvas.DrawPath(path, paint);
        }
    }

    static SKShader Linear((double X, double Y) start, (double X, double Y) end, SKColor[] colors, float[] positions) =>
        SKShader.CreateLinearGradient(Point(start), Point(end), colors, positions, SKShaderTileMode.Clamp);

    static SKPoint Point((double X, double Y) point) =>
        new((float) point.X, (float) point.Y);

    static SKMatrix Matrix(Matrix3x2 matrix) =>
        new(matrix.M11, matrix.M21, matrix.M31, matrix.M12, matrix.M22, matrix.M32, 0, 0, 1);
}
