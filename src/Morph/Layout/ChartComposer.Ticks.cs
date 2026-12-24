// The lines of a flat chart's axes, the tick marks on them and the gridlines across its plot. Read off PowerPoint 16's
// PDFs of 190 charts (2026-12-24 and 25): marks in, out and across at 12, 24 and 36pt in six faces, on axes that cross
// anywhere in the plot, reversed, second, logarithmic, of scatter plots and of 3 to 1000 categories.
sealed partial class ChartComposer
{
    /// <summary>
    /// Where the marks of an axis stand along it, as parts of its length from its left or its foot, and where its
    /// minor gridlines do.
    /// </summary>
    readonly record struct AxisMarks(IReadOnlyList<double> Major, IReadOnlyList<double> Minor, IReadOnlyList<double> MinorLines);

    // Those of a value axis. There is a minor one at each major one too, but no minor gridline under a major one.
    static AxisMarks Marks(ChartAxis? axis, ChartScale scale, List<double> ticks)
    {
        var major = ticks.ConvertAll(_ => scale.Fraction(_));
        if (axis is null or {MinorTicks: ChartTickMark.None, MinorGridlines: null})
        {
            return new(major, [], []);
        }

        var minor = scale.MinorTicks(axis).ConvertAll(_ => scale.Fraction(_));
        var taken = axis.MajorGridlines == null ? [] : major.Select(_ => Math.Round(_, 6)).ToHashSet();
        return new(major, minor, [.. minor.Where(_ => !taken.Contains(Math.Round(_, 6)))]);
    }

    // Those of an axis so many categories long. Its marks are between categories, or on them where its points are,
    // every so many of them, with a minor one halfway to the next and one more at the last. A minor gridline halfway
    // is left out beside major ones where that is between two categories too.
    static AxisMarks Marks(ChartAxis? axis, int length)
    {
        double Part(double categories) =>
            axis?.Reversed == true ? 1 - categories / length : categories / length;

        var major = new List<double>();
        var minor = new List<double>();
        var lines = new List<double>();
        var skip = axis?.MarkSkip ?? 1;
        for (var place = 0L; place <= length; place += skip)
        {
            major.Add(Part(place));
            if (axis?.MajorGridlines == null)
            {
                lines.Add(Part(place));
            }

            var half = place + skip / 2d;
            if (half > length)
            {
                continue;
            }

            minor.Add(Part(half));
            if (axis?.MajorGridlines == null ||
                skip % 2 == 1)
            {
                lines.Add(Part(half));
            }
        }

        minor.Add(major[^1]);
        return new(major, minor, lines);
    }

    // The gridlines at an axis's marks, the minor ones under the major. There is none where the line of the axis
    // that crosses it stands.
    static void Gridlines(ChartAxis? axis, AxisMarks marks, bool upright, ChartAxis? other, double otherLine, (float X, float Y, float Width, float Height) plot, List<PlacedItem> items)
    {
        IEnumerable<double> Free(IReadOnlyList<double> places) =>
            other is {Deleted: false, Line: not null}
                ? places.Where(_ => Math.Abs(_ - otherLine) > 1e-6)
                : places;

        if (axis?.MinorGridlines is { } thin)
        {
            var across = new List<(float, float, float, float)>();
            foreach (var place in Free(marks.MinorLines))
            {
                var at = Along(place, upright, plot);
                across.Add(upright ? (plot.X, at, plot.X + plot.Width, at) : (at, plot.Y, at, plot.Y + plot.Height));
            }

            AddRules(across, thin, items);
        }

        if (axis?.MajorGridlines is { } line)
        {
            foreach (var place in Free(marks.Major))
            {
                var at = Along(place, upright, plot);
                items.Add(upright
                    ? Rule(plot.X, at, plot.X + plot.Width, at, line)
                    : Rule(at, plot.Y, at, plot.Y + plot.Height, line));
            }
        }
    }

    // An axis's line at a part of the plot's width or height, moved so far right or up, with its marks. A mark is a
    // third of its labels' ascent long on each side of the line it is on and a minor one a quarter, in the line's
    // own colour and width. Out is where labels beside the axis stand, wherever its own do: beyond it, or before.
    // Past an axis with several levels of names it is a line that TierItems draws.
    void AxisLine(ChartAxis? axis, bool beyond, bool upright, double at, AxisMarks marks, (float X, float Y, float Width, float Height) plot, List<PlacedItem> items, float shift = 0, bool tiered = false)
    {
        if (axis is not {Deleted: false, Line: { } line})
        {
            return;
        }

        var level = upright ? plot.X + (float) at * plot.Width + shift : plot.Y + (float) (1 - at) * plot.Height - shift;
        items.Add(upright
            ? Rule(level, plot.Y, level, plot.Y + plot.Height, line)
            : Rule(plot.X, level, plot.X + plot.Width, level, line));

        var ascent = measurer.ExtentPoints(axis.Text.FontFamily, axis.Text.SizePoints, axis.Text.Bold, axis.Text.Italic).Ascent;
        var way = beyond == upright ? 1 : -1;
        var strokes = new List<(float, float, float, float)>();

        void Add(IReadOnlyList<double> places, ChartTickMark mark, float length, bool outside)
        {
            if (mark == ChartTickMark.None)
            {
                return;
            }

            var from = level - (mark == ChartTickMark.Outside ? 0 : way * length);
            var to = level + (mark == ChartTickMark.Inside || !outside ? 0 : way * length);
            if (from == to)
            {
                return;
            }

            foreach (var place in places)
            {
                var along = Along(place, upright, plot);
                strokes.Add(upright ? (from, along, to, along) : (along, from, along, to));
            }
        }

        Add(marks.Minor, axis.MinorTicks, ascent / 4, true);
        Add(marks.Major, axis.MajorTicks, ascent / 3, !tiered);
        AddRules(strokes, line, items);
    }

    // A place on an upright axis, as a part of its length from its foot, or on a level one from its left
    static float Along(double place, bool upright, (float X, float Y, float Width, float Height) plot) =>
        upright ? plot.Y + (float) (1 - place) * plot.Height : plot.X + (float) place * plot.Width;

    // Many straight rules in one stroke, as one shape in the box around them
    static void AddRules(List<(float X0, float Y0, float X1, float Y1)> rules, ChartStroke stroke, List<PlacedItem> items)
    {
        if (rules.Count == 0)
        {
            return;
        }

        var (left, top) = (rules.Min(_ => Math.Min(_.X0, _.X1)), rules.Min(_ => Math.Min(_.Y0, _.Y1)));
        var width = Math.Max(rules.Max(_ => Math.Max(_.X0, _.X1)) - left, 0.01f);
        var height = Math.Max(rules.Max(_ => Math.Max(_.Y0, _.Y1)) - top, 0.01f);
        items.Add(Shape(left, top, width, height, null, stroke, [.. rules.Select(_ => new[] {Part(_.X0, _.Y0), Part(_.X1, _.Y1)})]));

        (double, double) Part(float x, float y) =>
            ((x - left) / width, (y - top) / height);
    }
}
