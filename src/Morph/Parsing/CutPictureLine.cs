/// <summary>
/// The line round a picture that is cut to an outline, or whose line is dashed, as a shape of nothing but that line
/// to draw over the picture.
/// </summary>
/// <remarks>
/// Office lays the line from the cut outwards, and Word 16 writes where: the lines of pictures cut to all 185 of its
/// presets and to freeforms of one path and of several, against those of shapes of the same outlines (its XPS,
/// 2026-12-28). Each path of the outline has a line of its own.
/// <list type="bullet">
/// <item>A contour that closes is moved out by half the line's width from what its path covers by the even-odd rule,
/// into a hole as well, with sharp corners whatever the line's join, and that is stroked. So a round corner has half
/// the line's width for its radius, and nothing of the line is on the picture, which shows where that is clear.</item>
/// <item>One that is left open has such a line all round it: twice the line's width in all, and half of it past each
/// end.</item>
/// <item>A path no 3-D effect goes by (<see cref="ShapeLayer.LineCentred"/>), as most of the presets of several paths
/// have for their inner lines, is stroked as a shape's is, along its middle.</item>
/// <item>Dashes start from the topmost of the moved line's corners, and go clockwise round what is outside.</item>
/// </list>
/// </remarks>
static class CutPictureLine
{
    // Where a corner is sharper than a mitre of this limit reaches, the line's corner stops there
    const double limit = 8;

    // Within a tenth of a point of an ellipse 1000pt across
    const int ellipseCorners = 160;

    /// <summary>
    /// The line, from the corner of the picture's box, which for a picture that is not cut to contours starts a little
    /// up and left of it, about the same middle.
    /// </summary>
    /// <param name="width">The width of the picture's box.</param>
    /// <param name="height">The height of the picture's box.</param>
    /// <param name="outline">The line.</param>
    /// <param name="ellipse">Whether the picture is cut to the ellipse in its box, when it has no contours.</param>
    /// <param name="contours">What the picture is cut to, as shares of its box.</param>
    /// <param name="layers">What that is made of, where <paramref name="contours"/> do not say it.</param>
    /// <param name="rotationDegrees">How far the picture is turned.</param>
    /// <param name="flipHorizontal">Whether the picture is mirrored left to right.</param>
    /// <param name="flipVertical">Whether the picture is mirrored top to bottom.</param>
    public static FloatingShapeElement Of(
        double width,
        double height,
        ImageOutline outline,
        bool ellipse,
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contours,
        IReadOnlyList<ShapeLayer>? layers,
        double rotationDegrees = 0,
        bool flipHorizontal = false,
        bool flipVertical = false)
    {
        if (width <= 0 ||
            height <= 0)
        {
            return Line(0, false, null, null);
        }

        if (contours == null &&
            layers == null)
        {
            // Only a dash shows where a line begins, and a painter begins an ellipse at its left
            return Line(outline.PathOffset, ellipse, ellipse && outline.Dashes != null ? [Ellipse()] : null, null);
        }

        // One laid as a bevel says is centred on the cut (ImageOutlinePlacement)
        if (outline.Placement != ImageOutlinePlacement.Outside)
        {
            return Line(0, false, contours, layers);
        }

        layers ??= [new(contours!, Filled: false, Stroked: true)];
        return Line(0, false, contours, [.. layers.Where(_ => _.Stroked).Select(_ => _.LineCentred ? _ : Outside(_, width, height, outline.WidthPoints / 2))]);

        FloatingShapeElement Line(double offset, bool isEllipse, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths, IReadOnlyList<ShapeLayer>? parts) =>
            new()
            {
                WidthPoints = width + 2 * offset,
                HeightPoints = height + 2 * offset,
                HorizontalPositionPoints = -offset,
                VerticalPositionPoints = -offset,
                Preset = isEllipse ? PresetShape.Ellipse : PresetShape.Rect,
                Subpaths = subpaths,
                Layers = parts,
                LineColorHex = outline.ColorHex,
                LineAlpha = outline.Alpha,
                LineWidthPoints = outline.WidthPoints,
                LineDashPattern = outline.Dashes,
                RoundCap = outline.RoundCap,
                LineJoin = outline.Join,
                RotationDegrees = rotationDegrees,
                FlipHorizontal = flipHorizontal,
                FlipVertical = flipVertical
            };
    }

    /// <summary>
    /// The contours a picture is cut to with those its line reaches out to, as shares of its box: how far all of it
    /// draws.
    /// </summary>
    public static IEnumerable<IReadOnlyList<(double X, double Y)>> Reach(
        double width,
        double height,
        ImageOutline? outline,
        IReadOnlyList<IReadOnlyList<(double X, double Y)>>? contours,
        IReadOnlyList<ShapeLayer>? layers)
    {
        var cut = (contours ?? []).Concat((layers ?? []).SelectMany(_ => _.Subpaths));
        if (outline == null ||
            width <= 0 ||
            height <= 0 ||
            contours == null && layers == null)
        {
            return cut;
        }

        layers ??= [new(contours!, Filled: false, Stroked: true)];
        return cut.Concat(layers.Where(_ => _.Stroked).SelectMany(_ => Outside(_, width, height, outline.WidthPoints).Subpaths));
    }

    // A path with its line moved out from it, which closes whether the path does or not
    static ShapeLayer Outside(ShapeLayer path, double width, double height, double distance)
    {
        List<IReadOnlyList<(double X, double Y)>> open = [];
        List<IReadOnlyList<(double X, double Y)>> closed = [];
        foreach (var contour in path.Subpaths)
        {
            var points = Distinct(contour.Select(_ => (_.X * width, _.Y * height)));
            if (!path.Open)
            {
                if (points is [_, _, _, ..])
                {
                    closed.Add(WithoutEnd(points));
                    continue;
                }
            }

            if (points.Count > 1)
            {
                open.Add(points);
            }
        }

        var moved = EvenOddOutline.Of(closed)
            .Where(_ => _.Count > 2)
            .Select(_ => Moved(_, distance, closed: true))
            .Concat(open.Select(_ => Moved(_, distance, closed: false).Concat(Moved([.. _.Reverse()], distance, closed: false))))
            .Select(contour => FromTop([.. contour.Select(_ => (_.X / width, _.Y / height))]));
        return new([.. moved], Filled: false, Stroked: true);
    }

    static IReadOnlyList<(double X, double Y)> Ellipse() =>
        [.. Enumerable.Range(0, ellipseCorners).Select(_ => (0.5 + Math.Sin(_ * Math.Tau / ellipseCorners) / 2, 0.5 - Math.Cos(_ * Math.Tau / ellipseCorners) / 2))];

    // The same contour from the topmost of its points, and of those as high from the furthest left
    static IReadOnlyList<(double X, double Y)> FromTop(IReadOnlyList<(double X, double Y)> contour)
    {
        const double same = 1e-6;
        var first = 0;
        for (var index = 1; index < contour.Count; index++)
        {
            var (x, y) = contour[index];
            var top = contour[first];
            if (y < top.Y - same ||
                y < top.Y + same && x < top.X)
            {
                first = index;
            }
        }

        return [.. contour.Skip(first), .. contour.Take(first)];
    }

    static List<(double X, double Y)> Distinct(IEnumerable<(double X, double Y)> contour)
    {
        var points = new List<(double X, double Y)>();
        foreach (var point in contour)
        {
            if (points.Count == 0 ||
                !IsSame(point, points[^1]))
            {
                points.Add(point);
            }
        }

        return points;
    }

    // Without the point that brings a contour back to where it began
    static List<(double X, double Y)> WithoutEnd(List<(double X, double Y)> points)
    {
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

    // Each corner moved to where the two edges that meet there meet once each is moved to its left, and an end
    // that is one edge's alone straight to that edge's left
    static IEnumerable<(double X, double Y)> Moved(IReadOnlyList<(double X, double Y)> contour, double distance, bool closed)
    {
        for (var index = 0; index < contour.Count; index++)
        {
            var corner = contour[index];
            var previous = contour[(index + contour.Count - 1) % contour.Count];
            var next = contour[(index + 1) % contour.Count];
            var before = closed || index > 0 ? Left(previous, corner) : Left(corner, next);
            var after = closed || index < contour.Count - 1 ? Left(corner, next) : before;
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
