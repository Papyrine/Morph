/// <summary>
/// The edge of what contours cover by the even-odd rule, as contours that do not cross: clockwise down the page round
/// what is covered, and the other way round what is not within it. So what is left of every edge is outside.
/// </summary>
/// <remarks>
/// Word 16 lays the line round a picture cut to a five-pointed star drawn in one stroke along ten sides outside and
/// the five of its empty middle, and that of a bow tie in one line of six (its XPS, 2026-12-28): where pieces of the
/// edge meet in one point it goes on along the outside of what is covered.
/// </remarks>
static class EvenOddOutline
{
    // Each edge is held against every other
    const int mostEdges = 4000;

    // In points, as the contours are
    const double hair = 1e-6;

    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>> Of(IReadOnlyList<IReadOnlyList<(double X, double Y)>> contours)
    {
        var edges = contours
            .SelectMany(contour => contour.Select((point, index) => (From: point, To: contour[(index + 1) % contour.Count])))
            .Where(_ => _.From != _.To)
            .ToList();
        if (edges.Count <= mostEdges &&
            Crossed(edges) is { } pieces)
        {
            return Joined(pieces.Select(_ => Covering(_, edges)).OfType<Edge>());
        }

        // Nothing crosses, so depth says which is a hole
        var wound = ContourNesting.WoundByDepth(contours);
        return wound is [{ } only] && ContourNesting.Area(only) < 0 ? [[.. only.Reverse()]] : wound;
    }

    readonly record struct Edge((double X, double Y) From, (double X, double Y) To);

    // The edges parted wherever two meet, or null where no two do but at their ends
    static List<Edge>? Crossed(List<((double X, double Y) From, (double X, double Y) To)> edges)
    {
        var cuts = new List<(double Along, (double X, double Y) Point)>?[edges.Count];
        var crossed = false;
        for (var index = 0; index < edges.Count; index++)
        {
            for (var other = index + 1; other < edges.Count; other++)
            {
                Cross(index, other);
            }
        }

        if (!crossed)
        {
            return null;
        }

        var pieces = new List<Edge>();
        for (var index = 0; index < edges.Count; index++)
        {
            var from = edges[index].From;
            foreach (var (_, point) in (cuts[index] ?? []).OrderBy(_ => _.Along))
            {
                Add(from, point);
                from = point;
            }

            Add(from, edges[index].To);
        }

        return pieces;

        void Add((double X, double Y) from, (double X, double Y) to)
        {
            if (Key(from) != Key(to))
            {
                pieces.Add(new(from, to));
            }
        }

        void Cross(int index, int other)
        {
            var (from, to) = edges[index];
            var (otherFrom, otherTo) = edges[other];
            if (Math.Max(from.X, to.X) < Math.Min(otherFrom.X, otherTo.X) - hair ||
                Math.Min(from.X, to.X) > Math.Max(otherFrom.X, otherTo.X) + hair ||
                Math.Max(from.Y, to.Y) < Math.Min(otherFrom.Y, otherTo.Y) - hair ||
                Math.Min(from.Y, to.Y) > Math.Max(otherFrom.Y, otherTo.Y) + hair)
            {
                return;
            }

            // Where the end of one is on the other, whichever way both run
            Cut(index, otherFrom);
            Cut(index, otherTo);
            Cut(other, from);
            Cut(other, to);

            var (acrossX, acrossY) = (to.X - from.X, to.Y - from.Y);
            var (otherX, otherY) = (otherTo.X - otherFrom.X, otherTo.Y - otherFrom.Y);
            var turn = acrossX * otherY - acrossY * otherX;
            if (Math.Abs(turn) < 1e-9 * double.Hypot(acrossX, acrossY) * double.Hypot(otherX, otherY))
            {
                return;
            }

            var along = ((otherFrom.X - from.X) * otherY - (otherFrom.Y - from.Y) * otherX) / turn;
            var otherAlong = ((otherFrom.X - from.X) * acrossY - (otherFrom.Y - from.Y) * acrossX) / turn;
            var point = (X: from.X + along * acrossX, Y: from.Y + along * acrossY);
            if (IsWithin(edges[index], along) &&
                IsWithin(edges[other], otherAlong))
            {
                Bank(index, along, point);
                Bank(other, otherAlong, point);
            }
        }

        void Cut(int index, (double X, double Y) point)
        {
            var (from, to) = edges[index];
            var (x, y) = (to.X - from.X, to.Y - from.Y);
            var length = double.Hypot(x, y);
            var along = ((point.X - from.X) * x + (point.Y - from.Y) * y) / (length * length);
            if (IsWithin(edges[index], along) &&
                Math.Abs((point.X - from.X) * y - (point.Y - from.Y) * x) / length < hair)
            {
                Bank(index, along, point);
            }
        }

        void Bank(int index, double along, (double X, double Y) point)
        {
            crossed = true;
            (cuts[index] ??= []).Add((along, point));
        }
    }

    // Whether a place along an edge is clear of both its ends
    static bool IsWithin(((double X, double Y) From, (double X, double Y) To) edge, double along)
    {
        var margin = hair / double.Hypot(edge.To.X - edge.From.X, edge.To.Y - edge.From.Y);
        return along > margin && along < 1 - margin;
    }

    // A piece the way round that has what is covered to its right, or null for one that does not part it from the rest
    static Edge? Covering(Edge piece, List<((double X, double Y) From, (double X, double Y) To)> edges)
    {
        var (from, to) = piece;
        var length = double.Hypot(to.X - from.X, to.Y - from.Y);
        var (leftX, leftY) = ((to.Y - from.Y) / length * hair, (from.X - to.X) / length * hair);
        var (middleX, middleY) = ((from.X + to.X) / 2, (from.Y + to.Y) / 2);
        var left = Covers(edges, middleX + leftX, middleY + leftY);
        return left == Covers(edges, middleX - leftX, middleY - leftY)
            ? null
            : left
                ? new(to, from)
                : piece;
    }

    static bool Covers(List<((double X, double Y) From, (double X, double Y) To)> edges, double x, double y)
    {
        var covers = false;
        foreach (var (from, to) in edges)
        {
            if (from.Y > y != to.Y > y &&
                x < (to.X - from.X) * (y - from.Y) / (to.Y - from.Y) + from.X)
            {
                covers = !covers;
            }
        }

        return covers;
    }

    // The pieces end to end, from each to the one that turns furthest to the left: along the outside
    static IReadOnlyList<IReadOnlyList<(double X, double Y)>> Joined(IEnumerable<Edge> pieces)
    {
        var remaining = pieces
            .DistinctBy(_ => (Key(_.From), Key(_.To)))
            .GroupBy(_ => Key(_.From))
            .ToDictionary(_ => _.Key, _ => _.ToList());
        var contours = new List<IReadOnlyList<(double X, double Y)>>();
        foreach (var beginnings in remaining.Values)
        {
            while (beginnings.Count > 0)
            {
                // The first stays among those that remain until the way leads back to it
                var first = beginnings[0];
                var contour = new List<(double X, double Y)>();
                var piece = first;
                while (remaining.TryGetValue(Key(piece.To), out var onward) &&
                       onward.Count > 0)
                {
                    piece = onward.MaxBy(_ => Turn(piece, _));
                    onward.Remove(piece);
                    contour.Add(piece.From);
                    if (piece == first)
                    {
                        break;
                    }
                }

                beginnings.Remove(first);
                contours.Add(contour);
            }
        }

        return contours;
    }

    // How far to the left of one piece the next goes, from a half turn back to the right to one back to the left
    static double Turn(Edge piece, Edge next)
    {
        var (x, y) = (piece.To.X - piece.From.X, piece.To.Y - piece.From.Y);
        var (nextX, nextY) = (next.To.X - next.From.X, next.To.Y - next.From.Y);
        return Math.Atan2(y * nextX - x * nextY, x * nextX + y * nextY);
    }

    // Two points of one place, whichever pair of edges each was worked out from
    static (long X, long Y) Key((double X, double Y) point) =>
        ((long) Math.Round(point.X * 1e4), (long) Math.Round(point.Y * 1e4));
}
