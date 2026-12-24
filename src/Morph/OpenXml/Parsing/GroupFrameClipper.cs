/// <summary>
/// Clips a flattened group child's contours to its owning group's frame. Word cuts a group's
/// children at the group's extent box; the parse flattens groups into independent floating
/// elements, so without this a child extending past the frame paints where Word shows nothing
/// (labels/07's collage bleeding over the page's white margin, cards/13's stray white boxes).
/// The child box and the frame live in the SAME anchor-relative coordinates, so the clip is pure
/// geometry — each contour (in the shape's 0..1 unit square) is clipped against the frame
/// rectangle transformed into that unit space, via Sutherland–Hodgman.
/// </summary>
static class GroupFrameClipper
{
    /// <summary>
    /// Cuts a shape to its group's frame, both boxes in one coordinate space: the outline of the whole, or its
    /// rectangle where it has none, and each layer it is painted in. What it was before goes to
    /// <paramref name="fillOutline"/>, since a gradient still runs over that. False when nothing of the shape is
    /// inside the frame.
    /// </summary>
    public static bool TryClip(
        ref IReadOnlyList<IReadOnlyList<(double X, double Y)>>? subpaths,
        ref IReadOnlyList<ShapeLayer>? layers,
        ref IReadOnlyList<IReadOnlyList<(double X, double Y)>>? fillOutline,
        (double Left, double Top, double Width, double Height) shape,
        (double Left, double Top, double Width, double Height) frame)
    {
        var outline = subpaths ?? [[(0d, 0d), (1d, 0d), (1d, 1d), (0d, 1d)]];
        var clipped = Clip(outline);
        if (ReferenceEquals(clipped, outline))
        {
            return layers is not {Count: 0};
        }

        if (layers == null)
        {
            if (clipped.Count == 0)
            {
                return false;
            }
        }
        else
        {
            var cut = new List<ShapeLayer>();
            foreach (var layer in layers)
            {
                // An open line stays one, in as many pieces as the frame leaves of it
                var isLine = layer is {Stroked: true, Open: true};
                if ((layer.Filled || !isLine) &&
                    Clip(layer.Subpaths) is {Count: > 0} contours)
                {
                    cut.Add(layer with
                    {
                        Subpaths = contours,
                        Stroked = layer.Stroked && !isLine,
                        Open = false
                    });
                }

                if (isLine &&
                    ClipLines(layer.Subpaths, shape, frame) is {Count: > 0} lines)
                {
                    cut.Add(layer with
                    {
                        Subpaths = lines,
                        Filled = false
                    });
                }
            }

            if (cut.Count == 0)
            {
                return false;
            }

            layers = cut;
        }

        fillOutline = outline;
        subpaths = clipped;
        return true;

        IReadOnlyList<IReadOnlyList<(double X, double Y)>> Clip(IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours) =>
            GroupFrameClipper.Clip(contours, shape.Left, shape.Top, shape.Width, shape.Height, frame.Left, frame.Top, frame.Width, frame.Height);
    }

    /// <summary>The pieces of open contours that are inside the frame.</summary>
    static List<IReadOnlyList<(double X, double Y)>> ClipLines(
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours,
        (double Left, double Top, double Width, double Height) shape,
        (double Left, double Top, double Width, double Height) frame)
    {
        var left = (frame.Left - shape.Left) / shape.Width;
        var top = (frame.Top - shape.Top) / shape.Height;
        var right = left + frame.Width / shape.Width;
        var bottom = top + frame.Height / shape.Height;
        var pieces = new List<IReadOnlyList<(double X, double Y)>>();
        foreach (var contour in contours)
        {
            var piece = new List<(double X, double Y)>();
            for (var index = 1; index < contour.Count; index++)
            {
                var from = contour[index - 1];
                var to = contour[index];

                // How much of the segment is inside: from where it is past every side to where it leaves the first
                var enters = 0d;
                var leaves = 1d;
                Side(from.X - left, to.X - left);
                Side(right - from.X, right - to.X);
                Side(from.Y - top, to.Y - top);
                Side(bottom - from.Y, bottom - to.Y);
                if (enters >= leaves)
                {
                    End();
                    continue;
                }

                if (enters > 0 ||
                    piece.Count == 0)
                {
                    End();
                    piece.Add(Along(enters));
                }

                piece.Add(Along(leaves));

                (double X, double Y) Along(double share) =>
                    (from.X + (to.X - from.X) * share, from.Y + (to.Y - from.Y) * share);

                // How far each end is on the inner side of an edge
                void Side(double start, double end)
                {
                    if (start < 0 &&
                        end < 0)
                    {
                        leaves = 0;
                    }
                    else if (start < 0)
                    {
                        enters = Math.Max(enters, start / (start - end));
                    }
                    else if (end < 0)
                    {
                        leaves = Math.Min(leaves, start / (start - end));
                    }
                }
            }

            End();

            void End()
            {
                if (piece.Count > 1)
                {
                    pieces.Add(piece);
                }

                piece = [];
            }
        }

        return pieces;
    }

    /// <summary>
    /// Clips <paramref name="subpaths"/> (unit-square contours of a box at
    /// <paramref name="shapeLeft"/>/<paramref name="shapeTop"/> sized
    /// <paramref name="shapeWidth"/>×<paramref name="shapeHeight"/>) to the frame rectangle in
    /// the same coordinate space. Returns the clipped contours; an empty list when the shape
    /// lies fully outside the frame; or the ORIGINAL list when the shape lies fully inside
    /// (the common case — no allocation).
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>> Clip(
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> subpaths,
        double shapeLeft,
        double shapeTop,
        double shapeWidth,
        double shapeHeight,
        double frameLeft,
        double frameTop,
        double frameWidth,
        double frameHeight)
    {
        if (shapeWidth <= 0 || shapeHeight <= 0 || frameWidth <= 0 || frameHeight <= 0)
        {
            return subpaths;
        }

        // The frame in the shape's unit space.
        var clipLeft = (frameLeft - shapeLeft) / shapeWidth;
        var clipTop = (frameTop - shapeTop) / shapeHeight;
        var clipRight = clipLeft + frameWidth / shapeWidth;
        var clipBottom = clipTop + frameHeight / shapeHeight;

        // Shape fully inside the frame: nothing to do.
        if (clipLeft <= 0 &&
            clipTop <= 0 &&
            clipRight >= 1 &&
            clipBottom >= 1)
        {
            return subpaths;
        }

        var result = new List<IReadOnlyList<(double X, double Y)>>(subpaths.Count);
        foreach (var contour in subpaths)
        {
            var clipped = ClipContour(contour, clipLeft, clipTop, clipRight, clipBottom);
            if (clipped.Count >= 3)
            {
                result.Add(clipped);
            }
        }

        return result;
    }

    /// <summary>Sutherland–Hodgman polygon clip against an axis-aligned rectangle.</summary>
    public static List<(double X, double Y)> ClipContour(
        IReadOnlyList<(double X, double Y)> contour,
        double left,
        double top,
        double right,
        double bottom)
    {
        var points = new List<(double X, double Y)>(contour);
        points = ClipEdge(points, static (p, edge) => p.X >= edge, static (a, b, edge) => IntersectVertical(a, b, edge), left);
        points = ClipEdge(points, static (p, edge) => p.X <= edge, static (a, b, edge) => IntersectVertical(a, b, edge), right);
        points = ClipEdge(points, static (p, edge) => p.Y >= edge, static (a, b, edge) => IntersectHorizontal(a, b, edge), top);
        points = ClipEdge(points, static (p, edge) => p.Y <= edge, static (a, b, edge) => IntersectHorizontal(a, b, edge), bottom);
        return points;
    }

    static List<(double X, double Y)> ClipEdge(
        List<(double X, double Y)> points,
        Func<(double X, double Y), double, bool> inside,
        Func<(double X, double Y), (double X, double Y), double, (double X, double Y)> intersect,
        double edge)
    {
        if (points.Count == 0)
        {
            return points;
        }

        var output = new List<(double X, double Y)>(points.Count + 4);
        var previous = points[^1];
        var previousInside = inside(previous, edge);
        foreach (var current in points)
        {
            var currentInside = inside(current, edge);
            if (currentInside)
            {
                if (!previousInside)
                {
                    output.Add(intersect(previous, current, edge));
                }

                output.Add(current);
            }
            else if (previousInside)
            {
                output.Add(intersect(previous, current, edge));
            }

            previous = current;
            previousInside = currentInside;
        }

        return output;
    }

    static (double X, double Y) IntersectVertical((double X, double Y) a, (double X, double Y) b, double x)
    {
        var t = (x - a.X) / (b.X - a.X);
        return (x, a.Y + t * (b.Y - a.Y));
    }

    static (double X, double Y) IntersectHorizontal((double X, double Y) a, (double X, double Y) b, double y)
    {
        var t = (y - a.Y) / (b.Y - a.Y);
        return (a.X + t * (b.X - a.X), y);
    }
}
