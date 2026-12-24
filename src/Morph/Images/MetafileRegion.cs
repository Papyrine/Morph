/// <summary>
/// What a metafile clips to, in the device units its frame is measured in: trapezoids that do not overlap,
/// each between two levels with a straight side at its left and at its right. A clip region, a rectangle
/// turned by the world transform and the inside of a path all come to such trapezoids, and so does what is
/// left when one is taken from another, joined to it or crossed with it, so every mode of
/// <c>ExtSelectClipRgn</c> and <c>SelectClipPath</c> is one sweep down the edges of both.
/// </summary>
sealed class MetafileRegion
{
    readonly record struct Trapezoid(double Top, double Bottom, double LeftTop, double LeftBottom, double RightTop, double RightBottom);

    // An edge that runs down the page, from its upper end to its lower one. Winding is the way round its
    // figure it ran, and Other whether it is the second region's.
    readonly record struct Edge(double Top, double Bottom, double TopX, double BottomX, int Winding, bool Other)
    {
        public double At(double y)
        {
            if (y >= Bottom)
            {
                return BottomX;
            }

            return TopX + (BottomX - TopX) * (y - Top) / (Bottom - Top);
        }
    }

    // Two edges nearer than this, in device units, are one.
    const double near = 1e-6;

    // Contains looks through no more of a region than this: one of more is not asked again for each of the
    // thousands of figures it may clip.
    const int mostSearched = 64;

    readonly List<Trapezoid> trapezoids;

    MetafileRegion(List<Trapezoid> trapezoids)
    {
        this.trapezoids = trapezoids;
        if (trapezoids.Count > 0)
        {
            Left = trapezoids.Min(_ => Math.Min(_.LeftTop, _.LeftBottom));
            Top = trapezoids.Min(_ => _.Top);
            Right = trapezoids.Max(_ => Math.Max(_.RightTop, _.RightBottom));
            Bottom = trapezoids.Max(_ => _.Bottom);
        }
    }

    public double Left { get; }

    public double Top { get; }

    public double Right { get; }

    public double Bottom { get; }

    /// <summary>How many trapezoids it is made of, 0 for one that leaves nothing to draw in.</summary>
    public int Count => trapezoids.Count;

    public static MetafileRegion Rectangle(double left, double top, double right, double bottom)
    {
        if (left < right &&
            top < bottom)
        {
            return new([new(top, bottom, left, left, right, right)]);
        }

        return new([]);
    }

    /// <summary>
    /// The inside of figures, each closed from its last point to its first, by the even-odd rule or the
    /// nonzero one. Null when that takes more than is left of <paramref name="work"/>.
    /// </summary>
    public static MetafileRegion? Inside(IEnumerable<IReadOnlyList<(double X, double Y)>> figures, bool evenOdd, ref int work)
    {
        var edges = new List<Edge>();
        foreach (var figure in figures)
        {
            for (var index = 0; index < figure.Count; index++)
            {
                var from = figure[index];
                var to = figure[(index + 1) % figure.Count];
                if (from.Y < to.Y)
                {
                    edges.Add(new(from.Y, to.Y, from.X, to.X, 1, false));
                }
                else if (from.Y > to.Y)
                {
                    edges.Add(new(to.Y, from.Y, to.X, from.X, -1, false));
                }
            }
        }

        return Sweep(edges, (winding, _) => evenOdd ? (winding & 1) != 0 : winding != 0, ref work);
    }

    /// <summary>
    /// This region and another as one, by a mode of <c>CombineRgn</c>'s: 1 what is in both, 2 what is in
    /// either, 3 what is in one alone, 4 what is in this one and not in the other. Null when that takes more
    /// than is left of <paramref name="work"/>.
    /// </summary>
    public MetafileRegion? Combine(MetafileRegion other, uint mode, ref int work)
    {
        // What nearly every clip is, a box within a box.
        if (mode == 1 &&
            IsBox() &&
            other.IsBox())
        {
            return Rectangle(Math.Max(Left, other.Left), Math.Max(Top, other.Top), Math.Min(Right, other.Right), Math.Min(Bottom, other.Bottom));
        }

        work -= trapezoids.Count + other.trapezoids.Count;
        if (work < 0)
        {
            return null;
        }

        var edges = new List<Edge>((trapezoids.Count + other.trapezoids.Count) * 2);
        AddEdges(edges, trapezoids, false);
        AddEdges(edges, other.trapezoids, true);
        return Sweep(
            edges,
            (mine, others) => mode switch
            {
                1 => mine != 0 && others != 0,
                2 => mine != 0 || others != 0,
                3 => mine != 0 != (others != 0),
                _ => mine != 0 && others == 0
            },
            ref work);
    }

    /// <summary>This region moved. Null when there is less of <paramref name="work"/> left than it has parts.</summary>
    public MetafileRegion? Moved(double across, double down, ref int work)
    {
        work -= trapezoids.Count;
        return work < 0 ? null : new([.. trapezoids.Select(_ => new Trapezoid(_.Top + down, _.Bottom + down, _.LeftTop + across, _.LeftBottom + across, _.RightTop + across, _.RightBottom + across))]);
    }

    /// <summary>Whether a box is seen to lie wholly inside. One that does may still be answered no.</summary>
    public bool Contains(double left, double top, double right, double bottom)
    {
        if (trapezoids.Count > mostSearched)
        {
            return false;
        }

        foreach (var trapezoid in trapezoids)
        {
            if (top < trapezoid.Top - near ||
                bottom > trapezoid.Bottom + near)
            {
                continue;
            }

            var leftSide = Side(trapezoid, trapezoid.LeftTop, trapezoid.LeftBottom);
            var rightSide = Side(trapezoid, trapezoid.RightTop, trapezoid.RightBottom);
            if (left >= Math.Max(leftSide.At(top), leftSide.At(bottom)) - near &&
                right <= Math.Min(rightSide.At(top), rightSide.At(bottom)) + near)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>The corners of each trapezoid, clockwise, less those a triangle does not have.</summary>
    public IEnumerable<IReadOnlyList<(double X, double Y)>> Figures()
    {
        foreach (var trapezoid in trapezoids)
        {
            List<(double X, double Y)> corners = [(trapezoid.LeftTop, trapezoid.Top)];
            if (trapezoid.RightTop > trapezoid.LeftTop + near)
            {
                corners.Add((trapezoid.RightTop, trapezoid.Top));
            }

            corners.Add((trapezoid.RightBottom, trapezoid.Bottom));
            if (trapezoid.RightBottom > trapezoid.LeftBottom + near)
            {
                corners.Add((trapezoid.LeftBottom, trapezoid.Bottom));
            }

            yield return corners;
        }
    }

    /// <summary>Whether it is one upright rectangle.</summary>
    public bool IsBox() =>
        trapezoids is [var only] &&
        only.LeftTop == only.LeftBottom &&
        only.RightTop == only.RightBottom;

    static Edge Side(Trapezoid trapezoid, double topX, double bottomX) =>
        new(trapezoid.Top, trapezoid.Bottom, topX, bottomX, 1, false);

    static void AddEdges(List<Edge> edges, List<Trapezoid> trapezoids, bool other)
    {
        foreach (var trapezoid in trapezoids)
        {
            edges.Add(new(trapezoid.Top, trapezoid.Bottom, trapezoid.LeftTop, trapezoid.LeftBottom, 1, other));
            edges.Add(new(trapezoid.Top, trapezoid.Bottom, trapezoid.RightTop, trapezoid.RightBottom, -1, other));
        }
    }

    // Goes down the levels the edges start and end at, and those two of them cross at: between two such
    // levels the edges keep their order, so each stretch between neighbours is in or out from top to bottom.
    static MetafileRegion? Sweep(List<Edge> edges, Func<int, int, bool> inside, ref int work)
    {
        edges.Sort((first, second) => first.Top.CompareTo(second.Top));
        List<double> levels = [.. edges.SelectMany(_ => new[] {_.Top, _.Bottom}).Distinct().Order()];
        var made = new List<Trapezoid>();
        var active = new List<Edge>();
        var entering = 0;

        // Where the trapezoids of the level above start among those made.
        var above = 0;
        for (var level = 0; level + 1 < levels.Count; level++)
        {
            var top = levels[level];
            var bottom = levels[level + 1];
            active.RemoveAll(_ => _.Bottom <= top);
            while (entering < edges.Count && edges[entering].Top <= top)
            {
                active.Add(edges[entering++]);
            }

            for (var from = top; from < bottom;)
            {
                work -= active.Count + 1;
                if (work < 0)
                {
                    return null;
                }

                // Edges that meet at this level are told apart a little below it.
                var probe = Math.Min(from + near, from + (bottom - from) / 2);
                active.Sort((first, second) => first.At(probe).CompareTo(second.At(probe)));
                var to = bottom;
                for (var index = 0; index + 1 < active.Count; index++)
                {
                    to = Math.Min(to, Crossing(active[index], active[index + 1], probe, bottom));
                }

                var here = made.Count;
                AddBand(made, active, inside, from, to, above);
                above = here;
                from = to;
            }
        }

        // The ones continued below were left in place to be found, with nothing in them.
        made.RemoveAll(_ => _.Bottom <= _.Top);
        return new(made);
    }

    // The level two neighbours cross at, or the end of the band when they do not cross in it.
    static double Crossing(Edge left, Edge right, double from, double to)
    {
        var before = right.At(from) - left.At(from);
        var after = right.At(to) - left.At(to);
        if (after >= -near)
        {
            return to;
        }

        var level = from + (to - from) * before / (before - after);
        return level > from ? level : Math.Min(from + near, to);
    }

    static void AddBand(List<Trapezoid> made, List<Edge> active, Func<int, int, bool> inside, double from, double to, int above)
    {
        var mine = 0;
        var others = 0;
        var wasInside = false;
        var left = default(Edge);
        var last = made.Count;
        for (var index = 0; index < active.Count; index++)
        {
            var edge = active[index];
            if (edge.Other)
            {
                others += edge.Winding;
            }
            else
            {
                mine += edge.Winding;
            }

            // Where one part ends another may begin, and nothing is between them.
            if (index + 1 < active.Count &&
                active[index + 1] is var next &&
                next.At(from) - edge.At(from) < near &&
                next.At(to) - edge.At(to) < near)
            {
                continue;
            }

            var isInside = inside(mine, others);
            if (isInside == wasInside)
            {
                continue;
            }

            wasInside = isInside;
            if (isInside)
            {
                left = edge;
                continue;
            }

            var trapezoid = new Trapezoid(from, to, left.At(from), left.At(to), edge.At(from), edge.At(to));

            // One whose sides carry on from one above it is the same one, longer.
            while (above < last &&
                   made[above].LeftBottom < trapezoid.LeftTop - near)
            {
                above++;
            }

            if (above < last &&
                Continues(made[above], trapezoid))
            {
                trapezoid = trapezoid with
                {
                    Top = made[above].Top,
                    LeftTop = made[above].LeftTop,
                    RightTop = made[above].RightTop
                };
                made[above] = made[above] with
                {
                    Bottom = made[above].Top
                };
            }

            made.Add(trapezoid);
        }
    }

    static bool Continues(Trapezoid above, Trapezoid below) =>
        above.Bottom == below.Top &&
        Continues(above, above.LeftTop, above.LeftBottom, below, below.LeftTop, below.LeftBottom) &&
        Continues(above, above.RightTop, above.RightBottom, below, below.RightTop, below.RightBottom);

    static bool Continues(Trapezoid above, double aboveTop, double aboveBottom, Trapezoid below, double belowTop, double belowBottom) =>
        Math.Abs(aboveBottom - belowTop) < near &&
        Math.Abs((aboveBottom - aboveTop) / (above.Bottom - above.Top) - (belowBottom - belowTop) / (below.Bottom - below.Top)) * (below.Bottom - above.Top) < near;
}
