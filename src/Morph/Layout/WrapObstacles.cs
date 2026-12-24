/// <summary>
/// The floats of a page, or of a header or footer, that text is set beside: pictures and text boxes that
/// wrap, and text frames.
/// </summary>
sealed class WrapObstacles
{
    /// <summary>
    /// Half an inch: narrower than that beside a picture or a text box, the text is set below it.
    /// </summary>
    public const float LeastBesideDrawing = 36;

    // A box text keeps out of, its clearances taken in. FullWidth keeps text off its whole height.
    // LeastWidth is the narrowest room beside it that text is set in.
    readonly record struct Obstacle(float Left, float Top, float Right, float Bottom, bool FullWidth, WrapTextSide Side, float LeastWidth);

    readonly List<Obstacle> obstacles = [];

    public void Clear() =>
        obstacles.Clear();

    /// <summary>
    /// A box with text at its sides. An obstacle is as large as its clearances make it.
    /// </summary>
    public void AddBeside(float left, float top, float right, float bottom, WrapTextSide side, float leastWidth) =>
        obstacles.Add(new(left, top, right, bottom, FullWidth: false, side, leastWidth));

    /// <summary>A box with no text beside it, whatever room it leaves.</summary>
    public void AddAcross(float top, float bottom) =>
        obstacles.Add(new(0, top, 0, bottom, FullWidth: true, WrapTextSide.BothSides, 0));

    /// <summary>
    /// Where a paragraph starting at <paramref name="top"/> is set between <paramref name="left"/> and
    /// <paramref name="right"/>: the widest free stretch beside the floats. When none is wide enough (a
    /// float across the whole measure) the top goes below them. Constrained is false when the
    /// paragraph gets the full measure. The band is per paragraph: Word reflows back to the full measure
    /// below a float mid-paragraph, which is not modelled.
    /// </summary>
    public (float X, float Width, float Y, bool Constrained) Band(float left, float right, float top)
    {
        if (obstacles.Count == 0)
        {
            return (left, right - left, top, false);
        }

        // The paragraph's own first-line height is not known yet, so probe with a nominal line: a
        // paragraph starting just above a float still wraps beside it.
        const float probeHeight = 12f;

        var currentTop = top;
        for (var guard = 0; guard < 8; guard++)
        {
            float? clearTo = null;
            var leastWidth = 0f;
            List<(float Start, float End)> segments = [(left, right)];
            foreach (var obstacle in obstacles)
            {
                if (currentTop + probeHeight <= obstacle.Top || currentTop >= obstacle.Bottom)
                {
                    continue;
                }

                clearTo = clearTo is { } clear ? Math.Max(clear, obstacle.Bottom) : obstacle.Bottom;
                leastWidth = Math.Max(leastWidth, obstacle.LeastWidth);
                var blockLeft = obstacle.FullWidth ? left : Math.Max(left, obstacle.Left);
                var blockRight = obstacle.FullWidth ? right : Math.Min(right, obstacle.Right);
                var remaining = new List<(float Start, float End)>();
                foreach (var (start, end) in segments)
                {
                    if (blockRight <= start || blockLeft >= end)
                    {
                        remaining.Add((start, end));
                        continue;
                    }

                    // An explicit @wrapText side restricts which side of THIS float text may use;
                    // BothSides/Largest leave both segments available and the widest wins below, since a
                    // single band cannot carry both sides at once.
                    if (blockLeft > start &&
                        obstacle.Side != WrapTextSide.Right)
                    {
                        remaining.Add((start, blockLeft));
                    }

                    if (blockRight < end &&
                        obstacle.Side != WrapTextSide.Left)
                    {
                        remaining.Add((blockRight, end));
                    }
                }

                segments = remaining;
            }

            if (clearTo == null)
            {
                return (left, right - left, currentTop, false);
            }

            var bestStart = 0f;
            var bestWidth = 0f;
            foreach (var (start, end) in segments)
            {
                if (end - start > bestWidth)
                {
                    bestStart = start;
                    bestWidth = end - start;
                }
            }

            if (bestWidth > 0 &&
                bestWidth >= leastWidth)
            {
                return (bestStart, bestWidth, currentTop, true);
            }

            currentTop = clearTo.Value;
        }

        return (left, right - left, currentTop, false);
    }
}
