/// <summary>
/// The outline a tight or through wrap keeps text off, where its drawing stands on the page
/// (<see cref="WrapArea.Outline"/>), asked how far it reaches beside one line.
///
/// <para>Word-probed (Word 16, modes 12, 14 and 15, its XPS, 2026-12-25, a 200 by 100pt picture in a paragraph of
/// Arial 10): a line keeps off all the outline reaches across between the line's top and its foot, so beside a
/// diamond the text starts 23, 46, 69 and 92pt right of its middle, line by line, and 20pt text by its own taller
/// box. The clearances above and below move those two bounds, and the ones at the sides what is kept off.</para>
/// </summary>
sealed class WrapOutline
{
    readonly (float X, float Y)[] corners;
    readonly float distanceLeft;
    readonly float distanceTop;
    readonly float distanceRight;
    readonly float distanceBottom;

    public WrapOutline(IReadOnlyList<(double X, double Y)> outline, WrapArea area, float left, float top)
    {
        corners = new (float X, float Y)[outline.Count];
        for (var i = 0; i < corners.Length; i++)
        {
            corners[i] = (left + (float) outline[i].X, top + (float) outline[i].Y);
        }

        distanceLeft = (float) area.DistanceLeftPoints;
        distanceTop = (float) area.DistanceTopPoints;
        distanceRight = (float) area.DistanceRightPoints;
        distanceBottom = (float) area.DistanceBottomPoints;
        HasGaps = area.Wrap == WrapType.Through;
        Left = corners.Min(_ => _.X) - distanceLeft;
        Top = corners.Min(_ => _.Y) - distanceTop;
        Right = corners.Max(_ => _.X) + distanceRight;
        Bottom = corners.Max(_ => _.Y) + distanceBottom;
    }

    // The outline with its clearances, from end to end
    public float Left { get; }

    public float Top { get; }

    public float Right { get; }

    public float Bottom { get; }

    /// <summary>
    /// Whether text may stand in a gap of the outline as well as to either side of it, as <c>wrapThrough</c> has
    /// it and <c>wrapTight</c> does not.
    /// </summary>
    public bool HasGaps { get; }

    /// <summary>
    /// From where to where a line from <paramref name="top"/> to <paramref name="bottom"/> finds the outline, its
    /// clearances taken in; null when it finds none of it.
    /// </summary>
    public (float Left, float Right)? Reach(float top, float bottom)
    {
        var left = float.MaxValue;
        var right = float.MinValue;
        for (var i = 0; i < corners.Length; i++)
        {
            if (Side(i, top - distanceBottom, bottom + distanceTop) is var (from, to))
            {
                left = Math.Min(left, from);
                right = Math.Max(right, to);
            }
        }

        return left > right ? null : (left - distanceLeft, right + distanceRight);
    }

    /// <summary>
    /// The parts of a line from <paramref name="top"/> to <paramref name="bottom"/> that the outline reaches,
    /// clearances taken in. They may run into one another and come in no order.
    /// </summary>
    public IEnumerable<(float Left, float Right)> Parts(float top, float bottom)
    {
        var from = top - distanceBottom;
        var to = bottom + distanceTop;

        // Straight up from any point of the outline within the line is one of its sides, or else the line's top,
        // so between them those cover all of it
        for (var i = 0; i < corners.Length; i++)
        {
            if (Side(i, from, to) is var (left, right))
            {
                yield return (left - distanceLeft, right + distanceRight);
            }
        }

        foreach (var (left, right) in Across(from))
        {
            yield return (left - distanceLeft, right + distanceRight);
        }
    }

    // How far the side from one corner to the next reaches between two heights, null when it does not come there
    (float Left, float Right)? Side(int index, float from, float to)
    {
        var one = corners[index];
        var other = corners[(index + 1) % corners.Length];
        var (upper, lower) = one.Y <= other.Y ? (one, other) : (other, one);
        if (lower.Y < from ||
            upper.Y > to)
        {
            return null;
        }

        var start = upper.Y < from ? At(upper, lower, from) : upper.X;
        var end = lower.Y > to ? At(upper, lower, to) : lower.X;
        return (Math.Min(start, end), Math.Max(start, end));
    }

    // Where the outline is entered and left again at one height, left to right
    IEnumerable<(float Left, float Right)> Across(float height)
    {
        var crossings = new List<float>();
        for (var i = 0; i < corners.Length; i++)
        {
            var one = corners[i];
            var other = corners[(i + 1) % corners.Length];
            if (one.Y <= height != other.Y <= height)
            {
                crossings.Add(At(one, other, height));
            }
        }

        crossings.Sort();
        for (var i = 0; i + 1 < crossings.Count; i += 2)
        {
            yield return (crossings[i], crossings[i + 1]);
        }
    }

    static float At((float X, float Y) one, (float X, float Y) other, float height) =>
        one.X + (other.X - one.X) * (height - one.Y) / (other.Y - one.Y);
}
