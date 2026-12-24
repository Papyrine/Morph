/// <summary>
/// The fills of a shape that are more than a colour: a gradient where <see cref="GradientPlacement"/> puts
/// it, and a pattern, as the PDF's own shadings and tilings.
/// </summary>
static class PdfShapeFill
{
    // How far a fan's piece runs under the next, in points: a reader smooths the edges of two that only
    // meet, and what is behind the shape shows through as a hairline. A whole pixel of a 72 dpi page hides
    // it; at 0.3pt, 31 levels of 255 still showed there
    const double overlap = 1;

    /// <summary>The paint of a gradient of one piece. A fan is drawn by <see cref="DrawFan"/>.</summary>
    public static Paint Build(PlacedGradient gradient)
    {
        var stops = Stops(gradient);
        if (gradient is PlacedRadialGradient radial)
        {
            return Paint.RadialGradient(
                (float) radial.Focus.X,
                (float) radial.Focus.Y,
                0,
                (float) radial.Centre.X,
                (float) radial.Centre.Y,
                (float) radial.Radius,
                stops,
                transform: radial.Shape);
        }

        var linear = (PlacedLinearGradient) gradient;
        return Linear(linear.Start, linear.End, stops);
    }

    /// <summary>A pattern as one cell the reader repeats from the page's corner.</summary>
    public static Paint Build(PdfRenderContext context, Surface surface, PatternFill pattern) =>
        surface.CapturePattern(
            cell =>
            {
                foreach (var (colorHex, alpha, rectangles) in pattern.Layers())
                {
                    Pixels(cell, rectangles, context.GetFill(PdfRenderContext.ParseColor(colorHex).WithAlpha(alpha)));
                }
            },
            (float) PatternFill.CellPoints,
            (float) PatternFill.CellPoints);

    /// <summary>
    /// The paint of a fan for what is no outline to clip by, a run's glyphs: its pieces as one cell the size
    /// of the page, which the reader lays from the page's corner.
    /// </summary>
    public static Paint Build(Surface surface, PlacedFanGradient gradient, double pageWidth, double pageHeight) =>
        surface.CapturePattern(cell => DrawPieces(cell, gradient), (float) pageWidth, (float) pageHeight);

    /// <summary>A fan's pieces inside the outline.</summary>
    public static void DrawFan(Surface surface, PdfPath outline, FillRule rule, PlacedFanGradient gradient)
    {
        using (surface.PushClip(outline, rule))
        {
            DrawPieces(surface, gradient);
        }
    }

    static void DrawPieces(Surface surface, PlacedFanGradient gradient)
    {
        var stops = Stops(gradient);
        var pieces = gradient.Pieces;

        // The last piece to have each side: any other with it runs on under that one. One over another would be
        // twice as dense where they are not opaque
        var opaque = gradient.Stops.All(_ => _.Alpha >= 1);
        var sides = new Dictionary<(long, long, long, long), int>();
        for (var index = 0; opaque && index < pieces.Count; index++)
        {
            foreach (var (from, to) in Sides(pieces[index]))
            {
                sides[Key(from, to)] = index;
            }
        }

        for (var index = 0; index < pieces.Count; index++)
        {
            var piece = pieces[index];
            using var builder = new PathBuilder();
            PdfShapeDrawing.AddContour(builder, [.. piece.Outline], close: true);
            if (opaque)
            {
                var outwards = Math.Sign(ContourNesting.Area(piece.Outline)) * overlap;
                foreach (var (from, to) in Sides(piece).Where(_ => sides[Key(_.From, _.To)] > index))
                {
                    var length = Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));
                    var (acrossX, acrossY) = ((to.Y - from.Y) / length * outwards, (from.X - to.X) / length * outwards);
                    PdfShapeDrawing.AddContour(
                        builder,
                        [to, from, (from.X + acrossX, from.Y + acrossY), (to.X + acrossX, to.Y + acrossY)],
                        close: true);
                }
            }

            using var paint = Linear(piece.Start, piece.End, stops);
            PdfShapeDrawing.Fill(surface, builder.Build(), new(paint));
        }
    }

    static IEnumerable<((double X, double Y) From, (double X, double Y) To)> Sides(GradientPiece piece)
    {
        for (var index = 0; index < piece.Outline.Count; index++)
        {
            var from = piece.Outline[index];
            var to = piece.Outline[(index + 1) % piece.Outline.Count];
            if (Place(from) != Place(to))
            {
                yield return (from, to);
            }
        }
    }

    // The same for a side whichever way along it a piece goes
    static (long, long, long, long) Key((double X, double Y) from, (double X, double Y) to)
    {
        var (first, second) = (Place(from), Place(to));
        return first.CompareTo(second) < 0
            ? (first.X, first.Y, second.X, second.Y)
            : (second.X, second.Y, first.X, first.Y);
    }

    // Close enough to be one point, by a step that no round number of points is half of
    static (long X, long Y) Place((double X, double Y) point) =>
        ((long) Math.Round(point.X * 997.3), (long) Math.Round(point.Y * 997.3));

    static void Pixels(Surface surface, IReadOnlyList<(int X, int Y, int Width, int Height)> rectangles, Fill fill)
    {
        using var builder = new PathBuilder();
        foreach (var (x, y, width, height) in rectangles)
        {
            var left = x * PatternFill.PixelPoints;
            var top = y * PatternFill.PixelPoints;
            var right = left + width * PatternFill.PixelPoints;
            var bottom = top + height * PatternFill.PixelPoints;
            PdfShapeDrawing.AddContour(builder, [(left, top), (right, top), (right, bottom), (left, bottom)], close: true);
        }

        PdfShapeDrawing.Fill(surface, builder.Build(), fill);
    }

    static Paint Linear((double X, double Y) start, (double X, double Y) end, Krilla.GradientStop[] stops) =>
        Paint.LinearGradient((float) start.X, (float) start.Y, (float) end.X, (float) end.Y, stops);

    static Krilla.GradientStop[] Stops(PlacedGradient gradient) =>
    [
        .. gradient.Stops.Select(_ =>
        {
            var color = PdfRenderContext.ParseColor(_.ColorHex);
            return new Krilla.GradientStop((float) _.Position, Color.Rgb(color.R, color.G, color.B), (float) Math.Clamp(_.Alpha, 0, 1));
        })
    ];
}
