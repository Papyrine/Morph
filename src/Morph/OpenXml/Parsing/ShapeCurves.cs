/// <summary>
/// The curves of a shape's outline, cut into chords and added to the contour that ends where each begins. A
/// chord without a length is left out.
/// </summary>
static class ShapeCurves
{
    /// <summary>
    /// Adds an arc from the contour's last point, which is where the ellipse of these radii lies in the
    /// direction <paramref name="start"/>. The angles are in degrees, clockwise from three o'clock.
    /// </summary>
    public static void AddArc(
        List<(double X, double Y)> contour,
        double radiusX,
        double radiusY,
        double start,
        double sweep,
        double degreesPerChord,
        int fewestChords)
    {
        var from = ShapeFormula.EllipseAngle(radiusX, radiusY, start);
        var turn = ShapeFormula.EllipseAngle(radiusX, radiusY, start + sweep) - from;

        // A radius below nothing turns the ellipse's own angles about, and Office still goes round the way the
        // sweep says: a quarter turn of radii -40 and 40 draws three quarters
        if (sweep > 0 && turn < -0.001)
        {
            turn += 360;
        }
        else if (sweep < 0 && turn > 0.001)
        {
            turn -= 360;
        }

        var (x, y) = contour[^1];
        var first = ShapeFormula.Radians(from);
        var centerX = x - radiusX * Math.Cos(first);
        var centerY = y - radiusY * Math.Sin(first);

        var chords = Math.Max(fewestChords, (int) Math.Ceiling(Math.Abs(turn) / degreesPerChord));
        for (var chord = 1; chord <= chords; chord++)
        {
            var angle = ShapeFormula.Radians(from + turn * chord / chords);
            Add(contour, centerX + radiusX * Math.Cos(angle), centerY + radiusY * Math.Sin(angle));
        }
    }

    /// <summary>
    /// Adds a Bezier curve from the contour's last point: a quadratic one by its handle and its end, a cubic
    /// one by its two handles and its end.
    /// </summary>
    public static void AddCurve(List<(double X, double Y)> contour, ReadOnlySpan<(double X, double Y)> points, int chords)
    {
        var start = contour[^1];
        for (var chord = 1; chord <= chords; chord++)
        {
            var along = chord / (double) chords;
            var back = 1 - along;
            if (points.Length == 2)
            {
                Add(
                    contour,
                    back * back * start.X + 2 * back * along * points[0].X + along * along * points[1].X,
                    back * back * start.Y + 2 * back * along * points[0].Y + along * along * points[1].Y);
            }
            else
            {
                Add(
                    contour,
                    back * back * back * start.X + 3 * back * back * along * points[0].X + 3 * back * along * along * points[1].X + along * along * along * points[2].X,
                    back * back * back * start.Y + 3 * back * back * along * points[0].Y + 3 * back * along * along * points[1].Y + along * along * along * points[2].Y);
            }
        }
    }

    /// <summary>Adds a point that is not where the contour already ends.</summary>
    public static void Add(List<(double X, double Y)> contour, double x, double y)
    {
        if (contour.Count == 0 ||
            contour[^1] != (x, y))
        {
            contour.Add((x, y));
        }
    }
}
