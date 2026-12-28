/// <summary>Cuts a closed contour at the edges of a rectangle (Sutherland–Hodgman).</summary>
static class ContourClipper
{
    public static List<(double X, double Y)> Clip(
        IReadOnlyList<(double X, double Y)> contour,
        double left,
        double top,
        double right,
        double bottom)
    {
        var points = new List<(double X, double Y)>(contour);
        points = ClipEdge(points, static (point, edge) => point.X >= edge, IntersectVertical, left);
        points = ClipEdge(points, static (point, edge) => point.X <= edge, IntersectVertical, right);
        points = ClipEdge(points, static (point, edge) => point.Y >= edge, IntersectHorizontal, top);
        points = ClipEdge(points, static (point, edge) => point.Y <= edge, IntersectHorizontal, bottom);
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

    static (double X, double Y) IntersectVertical((double X, double Y) from, (double X, double Y) to, double edge)
    {
        var share = (edge - from.X) / (to.X - from.X);
        return (edge, from.Y + share * (to.Y - from.Y));
    }

    static (double X, double Y) IntersectHorizontal((double X, double Y) from, (double X, double Y) to, double edge)
    {
        var share = (edge - from.Y) / (to.Y - from.Y);
        return (from.X + share * (to.X - from.X), edge);
    }
}
