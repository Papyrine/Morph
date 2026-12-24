/// <summary>
/// The contours of an outline by which of them stand inside which.
/// </summary>
static class ContourNesting
{
    // Each is held against every other, and a file may hold any number
    const int mostContours = 500;

    /// <summary>
    /// The contours that filled by the nonzero rule cover what these cover by the even-odd one: each is wound the
    /// other way from the one it stands in. For a picture's cut, which has no rule of its own. Where two
    /// contours cross, or one crosses itself, what is covered twice stays covered.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>> WoundByDepth(IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours)
    {
        if (contours.Count is < 2 or > mostContours)
        {
            return contours;
        }

        var bounds = contours.Select(Bounds).ToList();
        var wound = new List<IReadOnlyList<(double X, double Y)>>(contours.Count);
        for (var index = 0; index < contours.Count; index++)
        {
            var contour = contours[index];
            var clockwise = true;
            for (var outer = 0; outer < contours.Count; outer++)
            {
                if (outer != index &&
                    IsWithin(bounds[index], bounds[outer]) &&
                    Contains(contours[outer], contour[0]))
                {
                    clockwise = !clockwise;
                }
            }

            wound.Add(Area(contour) > 0 == clockwise ? contour : [.. contour.Reverse()]);
        }

        return wound;
    }

    /// <summary>The area inside a contour, below zero for one that runs anticlockwise down the page.</summary>
    public static double Area(IReadOnlyList<(double X, double Y)> contour)
    {
        var area = 0d;
        for (var index = 0; index < contour.Count; index++)
        {
            var from = contour[index];
            var to = contour[(index + 1) % contour.Count];
            area += from.X * to.Y - to.X * from.Y;
        }

        return area / 2;
    }

    static (double Left, double Top, double Right, double Bottom) Bounds(IReadOnlyList<(double X, double Y)> contour) =>
        (contour.Min(_ => _.X), contour.Min(_ => _.Y), contour.Max(_ => _.X), contour.Max(_ => _.Y));

    static bool IsWithin((double Left, double Top, double Right, double Bottom) inner, (double Left, double Top, double Right, double Bottom) outer) =>
        inner.Left >= outer.Left &&
        inner.Top >= outer.Top &&
        inner.Right <= outer.Right &&
        inner.Bottom <= outer.Bottom;

    static bool Contains(IReadOnlyList<(double X, double Y)> contour, (double X, double Y) point)
    {
        var inside = false;
        var previous = contour[^1];
        foreach (var current in contour)
        {
            if (current.Y > point.Y != previous.Y > point.Y &&
                point.X < (previous.X - current.X) * (point.Y - current.Y) / (previous.Y - current.Y) + current.X)
            {
                inside = !inside;
            }

            previous = current;
        }

        return inside;
    }
}
