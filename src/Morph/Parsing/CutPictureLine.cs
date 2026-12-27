/// <summary>
/// The line round a picture that is cut to an outline, which Office lays from the cut outwards, as one to draw under
/// the picture.
/// </summary>
/// <remarks>
/// Word 16 moves each corner of the cut out by half the line's width, sharp, and strokes that (its XPS, an 8pt line
/// round a triangle and a star, 2026-12-28), so that a round corner has half the line's width for its radius. A
/// line twice as wide on the cut itself comes to the same where the corners are mitred, and has twice the radius
/// where they are round.
/// </remarks>
static class CutPictureLine
{
    // How much of the line the picture covers, in points, so that nothing shows between the two
    const double overlap = 0.5;

    // Where a corner is sharper than a mitre of this limit reaches, the line's corner stops there
    const double limit = 8;

    /// <summary>The outline to stroke, as shares of the picture's box, and how wide.</summary>
    public static (IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Subpaths, double WidthPoints) Of(
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? cut,
        double pictureWidth,
        double pictureHeight,
        ImageOutline outline)
    {
        if (cut == null ||
            outline.Join.Kind == StrokeJoinKind.Miter ||
            outline.WidthPoints <= overlap ||
            pictureWidth <= 0 ||
            pictureHeight <= 0)
        {
            return (cut, 2 * outline.WidthPoints);
        }

        var distance = (outline.WidthPoints - overlap) / 2;
        var contours = cut.Select(contour => Distinct([.. contour.Select(_ => (_.X * pictureWidth, _.Y * pictureHeight))])).ToList();
        if (contours.Any(_ => _.Count < 3))
        {
            return (cut, 2 * outline.WidthPoints);
        }

        // Wound by depth, what is left of every contour is outside the picture
        var wound = ContourNesting.WoundByDepth(contours);
        if (wound.Count == 1 &&
            ContourNesting.Area(wound[0]) < 0)
        {
            wound = [[.. wound[0].Reverse()]];
        }

        return
        (
            [.. wound.Select(contour => Moved(contour, distance).Select(_ => (_.X / pictureWidth, _.Y / pictureHeight)).ToList())],
            outline.WidthPoints + overlap
        );
    }

    static List<(double X, double Y)> Distinct(IReadOnlyList<(double X, double Y)> contour)
    {
        var points = new List<(double X, double Y)>(contour.Count);
        foreach (var point in contour)
        {
            if (points.Count == 0 ||
                !IsSame(point, points[^1]))
            {
                points.Add(point);
            }
        }

        while (points.Count > 1 &&
               IsSame(points[0], points[^1]))
        {
            points.RemoveAt(points.Count - 1);
        }

        return points;
    }

    static bool IsSame((double X, double Y) one, (double X, double Y) other) =>
        Math.Abs(one.X - other.X) < 1e-6 &&
        Math.Abs(one.Y - other.Y) < 1e-6;

    // Each corner moved to where the two edges that meet there meet once each is moved to its left
    static IEnumerable<(double X, double Y)> Moved(IReadOnlyList<(double X, double Y)> contour, double distance)
    {
        for (var index = 0; index < contour.Count; index++)
        {
            var corner = contour[index];
            var before = Left(contour[(index + contour.Count - 1) % contour.Count], corner);
            var after = Left(corner, contour[(index + 1) % contour.Count]);
            var reach = distance / Math.Max(1 + before.X * after.X + before.Y * after.Y, 2 / (limit * limit));
            yield return (corner.X + (before.X + after.X) * reach, corner.Y + (before.Y + after.Y) * reach);
        }
    }

    static (double X, double Y) Left((double X, double Y) from, (double X, double Y) to)
    {
        var length = double.Hypot(to.X - from.X, to.Y - from.Y);
        return ((to.Y - from.Y) / length, (from.X - to.X) / length);
    }
}
