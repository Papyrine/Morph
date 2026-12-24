/// <summary>
/// The floats of a page, or of a header or footer, that text is set beside: the pictures, text boxes, shapes,
/// groups and charts that wrap, and text frames.
/// </summary>
sealed class WrapObstacles
{
    /// <summary>
    /// The least room beside a drawing that Word sets text in. Word-probed (Word 16, modes 14 and 15,
    /// 2026-12-25): 17.9pt between a picture and the margin was left empty and 18pt took a letter, as they
    /// were between two pictures.
    /// </summary>
    public const float LeastBesideDrawing = 18;

    // What two positions worked out differently may part by and still be one. Less than the thousandth of a point
    // by which a float 11.5pt tall reaches past the 11.499pt line of Arial 10 beside it, which has the next line
    // go round it too where one of 11.49 does not (Word-probed 2026-12-25, and at 2, 3, 4, 7 and 8 lines).
    const float tolerance = 0.0005f;

    // Less than the hundredth of a point that parts what Word takes from what it does not (LeastBesideFrame)
    const float widthTolerance = 0.002f;

    // A box text keeps out of, its clearances taken in. FullWidth keeps text off its whole height.
    // LeastWidth is the narrowest room beside it that text is set in.
    readonly record struct Obstacle(float Left, float Top, float Right, float Bottom, bool FullWidth, WrapTextSide Side, float LeastWidth)
    {
        public bool Meets(float left, float right, float top, float bottom) =>
            bottom > Top + tolerance &&
            top < Bottom - tolerance &&
            (FullWidth || (Right > left && Left < right));

        // What it keeps from the text between `left` and `right`: its own width, and with it the side of it
        // that is not to have text.
        public (float Left, float Right) Blocks(float left, float right)
        {
            if (FullWidth)
            {
                return (left, right);
            }

            var side = Side;
            if (side == WrapTextSide.Largest)
            {
                side = Left - left >= right - Right ? WrapTextSide.Left : WrapTextSide.Right;
            }

            return side switch
            {
                WrapTextSide.Left => (Left, right),
                WrapTextSide.Right => (left, Right),
                _ => (Left, Right)
            };
        }
    }

    readonly List<Obstacle> obstacles = [];

    public bool Any => obstacles.Count > 0;

    public void Clear() =>
        obstacles.Clear();

    /// <summary>
    /// A box with text at its sides. An obstacle is as large as its clearances make it.
    /// </summary>
    public void AddBeside(float left, float top, float right, float bottom, WrapTextSide side, float leastWidth) =>
        obstacles.Add(new(left, top, right, bottom, FullWidth: false, side, leastWidth));

    /// <summary>What text keeps clear of round a drawing that stands at (<paramref name="left"/>, <paramref name="top"/>).</summary>
    public void Add(WrapArea area, float left, float top)
    {
        var box = area.Box;
        var boxTop = top + (float) (box.Top - area.DistanceTopPoints);
        var boxBottom = top + (float) (box.Top + box.Height + area.DistanceBottomPoints);

        // A line without height, or one without width beside the text, is in nothing's way until it has effects
        // or clearances (Word-probed 2026-12-25: a horizontal line wrapped square or top and bottom, 20pt down)
        if (area.Wrap is WrapType.Square or WrapType.TopAndBottom &&
            boxBottom - boxTop <= tolerance)
        {
            return;
        }

        if (area.Wrap == WrapType.TopAndBottom)
        {
            AddAcross(boxTop, boxBottom);
            return;
        }

        AddBeside(
            left + (float) (box.Left - area.DistanceLeftPoints),
            boxTop,
            left + (float) (box.Left + box.Width + area.DistanceRightPoints),
            boxBottom,
            area.Side,
            LeastBesideDrawing);
    }

    /// <summary>How many there are, for <see cref="ForgetFrom"/>.</summary>
    public int Count => obstacles.Count;

    /// <summary>Takes back those added since there were <paramref name="count"/>.</summary>
    public void ForgetFrom(int count)
    {
        if (obstacles.Count > count)
        {
            obstacles.RemoveRange(count, obstacles.Count - count);
        }
    }

    /// <summary>A box with no text beside it, whatever room it leaves.</summary>
    public void AddAcross(float top, float bottom) =>
        obstacles.Add(new(0, top, 0, bottom, FullWidth: true, WrapTextSide.BothSides, 0));

    /// <summary>
    /// Whether anything stands in the way of text from <paramref name="top"/> to <paramref name="bottom"/>
    /// between <paramref name="left"/> and <paramref name="right"/>.
    /// </summary>
    public bool Meet(float left, float right, float top, float bottom)
    {
        foreach (var obstacle in obstacles)
        {
            if (obstacle.Meets(left, right, top, bottom))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// The room a line from <paramref name="top"/> to <paramref name="bottom"/> has between
    /// <paramref name="left"/> and <paramref name="right"/>, from the left on: a stretch on each side of every
    /// float the line meets, less those too narrow for text. The whole of it, and one stretch, when it meets
    /// none.
    /// </summary>
    public IReadOnlyList<(float Left, float Right)> Stretches(float left, float right, float top, float bottom)
    {
        List<(float Left, float Right)>? free = null;
        var least = 0f;
        foreach (var obstacle in obstacles)
        {
            if (!obstacle.Meets(left, right, top, bottom))
            {
                continue;
            }

            free ??= [(left, right)];
            least = Math.Max(least, obstacle.LeastWidth);
            var (blockLeft, blockRight) = obstacle.Blocks(left, right);
            for (var index = free.Count - 1; index >= 0; index--)
            {
                var (start, end) = free[index];
                if (blockRight <= start ||
                    blockLeft >= end)
                {
                    continue;
                }

                // What is too narrow already is let go of here, so that a page of floats without number leaves
                // no more stretches than the line has room for
                free.RemoveAt(index);
                if (blockRight < end &&
                    end - blockRight >= least - widthTolerance)
                {
                    free.Insert(index, (blockRight, end));
                }

                if (blockLeft > start &&
                    blockLeft - start >= least - widthTolerance)
                {
                    free.Insert(index, (start, blockLeft));
                }
            }
        }

        if (free == null)
        {
            return [(left, right)];
        }

        free.RemoveAll(_ => _.Right - _.Left < least - widthTolerance);
        return free;
    }

    /// <summary>
    /// Where to try again below a line no float it meets leaves room for: the foot of the one that ends first.
    /// Null when it meets none.
    /// </summary>
    public float? Below(float left, float right, float top, float bottom)
    {
        float? below = null;
        foreach (var obstacle in obstacles)
        {
            if (obstacle.Meets(left, right, top, bottom))
            {
                below = Math.Min(below ?? float.MaxValue, obstacle.Bottom);
            }
        }

        return below;
    }
}
