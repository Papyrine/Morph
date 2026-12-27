/// <summary>
/// The curve Office draws a smoothed line as (<c>c:smooth</c>): a cubic Bézier from each point to the next,
/// whose arms lie along the line between the points either side. Read off the control points of PowerPoint
/// 16's own PDF (2026-12-24), for lines, stacked lines, scatters and stock charts alike.
/// </summary>
static class SmoothedLine
{
    // How far, in points, the strokes drawn may stand off the curve
    const double tolerance = 0.02;
    const int mostStrokes = 64;

    /// <summary>
    /// The curves of a run of a line, unbroken, from each of its points to the next, as the points each goes
    /// through from end to end.
    /// <paramref name="startsAtGap"/> and <paramref name="endsAtGap"/> say that the line goes on past a
    /// blank there: such an end's curve sets off half as far as one at the line's own end.
    /// </summary>
    public static List<List<(float X, float Y)>> Curves(IReadOnlyList<(float X, float Y)> points, bool startsAtGap, bool endsAtGap)
    {
        var curves = new List<List<(float X, float Y)>>();
        for (var index = 1; index < points.Count; index++)
        {
            var from = points[index - 1];
            var to = points[index];
            var before = index > 1 ? points[index - 2] : startsAtGap ? from : Mirrored(to, from);
            var after = index < points.Count - 1 ? points[index + 1] : endsAtGap ? to : Mirrored(from, to);

            // A sixth of the way from the point before to the one after, and no more than half as long as
            // the stroke itself, by the longer of the two arms
            var length = Distance(from, to);
            var reach = Math.Min(1 / 6d, Math.Min(Share(length, Distance(before, to)), Share(length, Distance(from, after))));
            List<(float X, float Y)> curve = [from];
            curves.Add(curve);
            Add(
                curve,
                from,
                (from.X + (to.X - before.X) * reach, from.Y + (to.Y - before.Y) * reach),
                (to.X - (after.X - from.X) * reach, to.Y - (after.Y - from.Y) * reach),
                to);
        }

        return curves;
    }

    static double Share(double length, double across) =>
        across > 0 ? length / (2 * across) : double.PositiveInfinity;

    static (float X, float Y) Mirrored((float X, float Y) point, (float X, float Y) about) =>
        (2 * about.X - point.X, 2 * about.Y - point.Y);

    static double Distance((float X, float Y) from, (float X, float Y) to) =>
        Math.Sqrt(Math.Pow((double) to.X - from.X, 2) + Math.Pow((double) to.Y - from.Y, 2));

    // One curve, in as many strokes as keep to it (Wang's bound on a cubic's distance from its chords)
    static void Add(List<(float X, float Y)> curve, (float X, float Y) from, (double X, double Y) leaving, (double X, double Y) arriving, (float X, float Y) to)
    {
        var first = Math.Sqrt(Math.Pow(from.X - 2 * leaving.X + arriving.X, 2) + Math.Pow(from.Y - 2 * leaving.Y + arriving.Y, 2));
        var second = Math.Sqrt(Math.Pow(leaving.X - 2 * arriving.X + to.X, 2) + Math.Pow(leaving.Y - 2 * arriving.Y + to.Y, 2));
        var strokes = (int) Math.Clamp(Math.Ceiling(Math.Sqrt(0.75 * Math.Max(first, second) / tolerance)), 1, mostStrokes);
        for (var stroke = 1; stroke < strokes; stroke++)
        {
            var along = stroke / (double) strokes;
            curve.Add(((float) At(along, from.X, leaving.X, arriving.X, to.X), (float) At(along, from.Y, leaving.Y, arriving.Y, to.Y)));
        }

        curve.Add(to);
    }

    static double At(double along, double from, double leaving, double arriving, double to)
    {
        var left = 1 - along;
        return left * left * left * from +
               3 * left * left * along * leaving +
               3 * left * along * along * arriving +
               along * along * along * to;
    }
}
