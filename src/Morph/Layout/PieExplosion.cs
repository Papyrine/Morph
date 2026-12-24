/// <summary>
/// Slices pulled out of a pie or doughnut (<c>c:explosion</c>), as PowerPoint 16 pulls them (probed
/// 2026-12-24 at 10, 25, 50, 100 and 200%). The series' own percent shrinks the pie by that share of its
/// radius, so that its slices, each moved out along its middle by the same share of the new radius, reach as
/// far as the whole pie did. A point's percent stands over the series' for how far its slice moves, and does
/// not shrink the pie, so its slice may leave the plot, though not the chart.
/// </summary>
static class PieExplosion
{
    /// <summary>The percent as Office takes it, no more than its dialogs go to.</summary>
    public static double Percent(double? stated) =>
        stated is > 0 ? Math.Min(stated.Value, 400) : 0;

    /// <summary>The diameter of a pie whose slices are pulled out by so many percent.</summary>
    public static double Shrink(double diameter, double percent) =>
        diameter / (1 + percent / 100);

    /// <summary>
    /// How far a slice moves: its percent of the radius along <paramref name="middle"/>, in degrees past
    /// twelve, or the most whole percents that keep its outline inside the chart's box.
    /// </summary>
    public static (double X, double Y) Offset(
        double percent,
        double middle,
        IReadOnlyList<(double X, double Y)> contour,
        (double X, double Y, double Diameter) circle,
        (double X, double Y, double Width, double Height) chart)
    {
        if (percent <= 0)
        {
            return (0, 0);
        }

        var radians = middle * Math.PI / 180;
        var distance = percent / 100 * circle.Diameter / 2;
        var across = distance * Math.Sin(radians);
        var down = -distance * Math.Cos(radians);

        // The share of a move that ends inside the box, along one of its sides
        static double Share(double move, double from, double to, double start, double end)
        {
            if (Math.Abs(move) < 1e-9)
            {
                return 1;
            }

            var room = move > 0 ? end - to : from - start;
            return Math.Clamp(room / Math.Abs(move), 0, 1);
        }

        var share = Math.Min(
            Share(
                across,
                circle.X + contour.Min(_ => _.X) * circle.Diameter,
                circle.X + contour.Max(_ => _.X) * circle.Diameter,
                chart.X,
                chart.X + chart.Width),
            Share(
                down,
                circle.Y + contour.Min(_ => _.Y) * circle.Diameter,
                circle.Y + contour.Max(_ => _.Y) * circle.Diameter,
                chart.Y,
                chart.Y + chart.Height));
        if (share < 1)
        {
            share = Math.Floor(percent * share + 1e-6) / percent;
        }

        return (across * share, down * share);
    }
}
