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

        // One over another would be twice as dense where they are not opaque
        var opaque = gradient.Stops.All(_ => _.Alpha >= 1);
        for (var index = 0; index < pieces.Count; index++)
        {
            // The one drawn next covers what this one has over the side they share, and the last does the
            // same for the first
            var piece = pieces[index].Outline;
            if (opaque &&
                index + 1 < pieces.Count &&
                Meet(piece, pieces[index + 1].Outline))
            {
                piece = [piece[0], piece[1], piece[2], .. Moved(piece[3], piece[4], piece[0], piece[2])];
            }

            if (opaque &&
                index == 0 &&
                pieces.Count > 1 &&
                Meet(pieces[^1].Outline, piece))
            {
                piece = [piece[0], .. Moved(piece[0], piece[1], piece[2], piece[3]), .. piece.Skip(3)];
            }

            using var paint = Linear(pieces[index].Start, pieces[index].End, stops);
            PdfShapeDrawing.Fill(surface, Polygon(piece), new(paint));
        }
    }

    // Whether the last side of one piece is the first of another
    static bool Meet(IReadOnlyList<(double X, double Y)> piece, IReadOnlyList<(double X, double Y)> next) =>
        Math.Abs(piece[3].X - next[2].X) < 1e-3 &&
        Math.Abs(piece[3].Y - next[2].Y) < 1e-3;

    // A side's points, moved the overlap's width straight across it, away from a point of the piece it is of
    static IEnumerable<(double X, double Y)> Moved((double X, double Y) from, (double X, double Y) middle, (double X, double Y) to, (double X, double Y) inside)
    {
        var length = Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));
        if (length < 1e-6)
        {
            return [from, middle, to];
        }

        var acrossX = (to.Y - from.Y) / length * overlap;
        var acrossY = (from.X - to.X) / length * overlap;
        if ((inside.X - from.X) * acrossX + (inside.Y - from.Y) * acrossY > 0)
        {
            (acrossX, acrossY) = (-acrossX, -acrossY);
        }

        return
        [
            (from.X + acrossX, from.Y + acrossY),
            (middle.X + acrossX, middle.Y + acrossY),
            (to.X + acrossX, to.Y + acrossY)
        ];
    }

    static PdfPath Polygon(IReadOnlyList<(double X, double Y)> points)
    {
        using var builder = new PathBuilder();
        PdfShapeDrawing.AddContour(builder, [.. points], close: true);
        return builder.Build();
    }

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
