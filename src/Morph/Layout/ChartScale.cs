/// <summary>
/// A value axis's range and the step between its ticks, and how far along it a value stands. On a
/// logarithmic axis (<c>c:logBase</c>) the step is the factor from one tick to the next.
/// </summary>
readonly record struct ChartScale(double Minimum, double Maximum, double Step, bool Reversed = false, bool Logarithmic = false)
{
    /// <summary>
    /// Where the other axis crosses this one, if it does not say, and its bars stand: at 0, or at 1 on a
    /// logarithmic axis, or at the end of the axis nearest it.
    /// </summary>
    public double Origin => Math.Clamp(Logarithmic ? 1 : 0, Minimum, Maximum);

    /// <summary>The value the other axis crosses this one at, which its bars stand on too.</summary>
    public double Crossing(ChartAxis? other)
    {
        if (other?.CrossesAt is { } at)
        {
            return Math.Clamp(at, Minimum, Maximum);
        }

        return other?.Crosses switch
        {
            ChartCrossing.Minimum => Minimum,
            ChartCrossing.Maximum => Maximum,
            _ => Origin
        };
    }

    /// <summary>
    /// How far along the axis a value stands, from nothing at one end to 1 at the other. A value far past an
    /// axis's fixed end is held at a thousand times its length: nothing beyond the plot shows, a line out to
    /// such a point still leaves the plot where it should, and a coordinate stays one a painter can draw.
    /// What has no logarithm stands where the bars do.
    /// </summary>
    public double Fraction(double value)
    {
        double fraction;
        if (Logarithmic)
        {
            var least = Math.Log(Minimum);
            fraction = (Math.Log(value > 0 ? value : 1) - least) / (Math.Log(Maximum) - least);
        }
        else
        {
            fraction = (value - Minimum) / (Maximum - Minimum);
        }

        fraction = Math.Clamp(fraction, -1000, 1000);
        return Reversed ? 1 - fraction : fraction;
    }

    /// <summary>
    /// The most steps an automatic axis takes, however long it is. Seen from above, a surface's takes fewer:
    /// PowerPoint ends chart-surface's contour, whose data reach 5, at 5 in steps of 1, not of a half.
    /// </summary>
    public const double MostSteps = 10;

    /// <summary>
    /// An ordinary axis over values from <paramref name="low"/> to <paramref name="high"/>. Its own minimum,
    /// maximum and unit stand; what it does not say is worked out as PowerPoint 16 does (2026-12-24, over
    /// a hundred charts):
    ///
    /// It takes in 0, unless the values keep within a sixth of the greatest, when it starts below the least
    /// by half of what they spread over (84 to 100 starts at 76 and 83.3 to 100 at 0). It leaves room past its
    /// data as <paramref name="padding"/> says. Its unit is the smallest of 1, 2 or 5 times a power of ten that
    /// takes no more than <paramref name="most"/> steps over that range, and its ends are the multiples of it
    /// around the range, or as many units from a fixed minimum.
    /// </summary>
    /// <param name="reach">How far bubbles stand past their points, of what the axis would run over without them.</param>
    /// <param name="shares">Whether the values are shares of a whole, which the axis goes no further than.</param>
    public static ChartScale Automatic(double low, double high, ChartAxis? axis, double most, ChartPadding padding, double reach = 0, bool shares = false)
    {
        most = Math.Min(most, MostSteps);
        // An end the axis fixes stands for the data's own
        low = axis?.Minimum ?? low;
        high = axis?.Maximum ?? high;
        if (low > high)
        {
            (low, high) = axis?.Minimum == null ? (high, high) : (low, low);
        }

        var spread = high - low;
        var narrow = low > 0 && spread > 0 && spread <= high / 6 * (1 + 1e-9) ||
                     high < 0 && spread > 0 && spread <= -low / 6 * (1 + 1e-9);
        var opening = padding == ChartPadding.Both ? 0 : spread / 2;
        var from = axis?.Minimum ?? (low <= 0 ? low : narrow ? low - opening : 0);
        var to = axis?.Maximum ?? (high >= 0 ? high : narrow ? high + opening : 0);
        if (to <= from)
        {
            // By 1, or for a bound so large that 1 is lost in it, by enough to tell the two apart
            to = from + Math.Max(1, Math.Abs(from) * 1e-6);
        }

        // Past values above nothing the room is at the top, and past those below it at the foot, or at both where
        // a scatter's axis starts away from 0
        var room = padding == ChartPadding.None ? 0 : 0.05 * (to - from);
        var both = narrow && padding == ChartPadding.Both;
        var least = low < 0 || both ? from - room : from;
        var greatest = high > 0 || both ? to + room : to;
        if (reach > 0)
        {
            var past = reach * (greatest - least);
            least = Math.Min(least, low - past);
            greatest = Math.Max(greatest, high + past);
        }

        if (shares)
        {
            (least, greatest) = (Math.Max(-1, least), Math.Min(1, greatest));
        }

        (least, greatest) = (axis?.Minimum ?? least, axis?.Maximum ?? greatest);

        // A unit that sets more ticks than an axis could show apart is a damaged file's: one of 1E-300 had
        // the ticks counted until memory ran out
        var range = greatest - least;
        var unit = axis?.MajorUnit is > 0 and var own && own * mostTicks >= range ? own : Unit(range, most);
        var minimum = axis?.Minimum ?? Math.Floor(least / unit + 1e-9) * unit;
        var start = axis?.Minimum ?? 0;
        var maximum = axis?.Maximum ?? start + Math.Ceiling((greatest - start) / unit - 1e-9) * unit;
        return new(minimum, maximum, unit, axis?.Reversed == true);
    }

    // The smallest of 1, 2 and 5 times a power of ten that takes no more steps than this over a range
    static double Unit(double range, double most)
    {
        var unit = Math.Pow(10, Math.Floor(Math.Log10(range / most)));
        foreach (var step in new[]
                 {
                     1,
                     2,
                     5
                 })
        {
            if (range <= most * unit * step * (1 + 1e-9))
            {
                return unit * step;
            }
        }

        return unit * 10;
    }

    /// <summary>
    /// A logarithmic axis over values from <paramref name="least"/>, the smallest over nothing, to
    /// <paramref name="greatest"/>. It runs from 1, or from the power of its base at or under a least value
    /// below 1, to the power at or over the greatest, with no room left past it. Its ticks are a base apart,
    /// or as many powers of it as leave no more steps than <paramref name="most"/>. Read off PowerPoint 16
    /// (2026-12-24): twelve decades on a chart 163pt tall with 9pt labels are ticked every second one.
    /// </summary>
    public static ChartScale Powers(double least, double greatest, ChartAxis axis, double most)
    {
        var logBase = axis.LogBase!.Value;

        double Power(double value, Func<double, double> round, double nudge) =>
            Math.Clamp(Math.Pow(logBase, round(Math.Log(value) / Math.Log(logBase) + nudge)), 1e-300, 1e300);

        var minimum = axis.Minimum is > 0 and var low
            ? Math.Clamp(low, 1e-300, 1e300)
            : least is > 0 and < 1
                ? Power(least, Math.Floor, 1e-9)
                : 1;
        var maximum = axis.Maximum is > 0 and var high
            ? Math.Clamp(high, 1e-300, 1e300)
            : greatest > 1
                ? Power(greatest, Math.Ceiling, -1e-9)
                : 1;
        if (maximum <= minimum)
        {
            maximum = minimum * logBase;
        }

        var range = Math.Log(maximum) - Math.Log(minimum);
        var factor = logBase;
        if (axis.MajorUnit is > 1 and var own &&
            range / Math.Log(own) <= mostTicks)
        {
            factor = own;
        }
        else
        {
            factor = Math.Pow(logBase, Math.Max(1, Math.Ceiling(range / Math.Log(logBase) / most - 1e-9)));
        }

        return new(minimum, maximum, factor, axis.Reversed, true);
    }

    const int mostTicks = 1000;

    /// <summary>
    /// The ticks from the axis's minimum to its maximum, a step apart. A step too small to move a tick of
    /// this size at all still comes to an end.
    /// </summary>
    public List<double> Ticks()
    {
        var ticks = new List<double>();
        if (Logarithmic)
        {
            var past = Maximum * (1 + 1e-9);
            for (var tick = Minimum; tick <= past && ticks.Count <= mostTicks; tick = Minimum * Math.Pow(Step, ticks.Count))
            {
                ticks.Add(tick);
            }

            return ticks;
        }

        for (var tick = Minimum; tick <= Maximum + Step * 1e-6 && ticks.Count <= mostTicks; tick += Step)
        {
            ticks.Add(Math.Abs(tick) < Step * 1e-9 ? 0 : tick);
        }

        return ticks;
    }

    const int mostMinorTicks = 10_000;

    /// <summary>
    /// The minor ticks, those that are ticks too among them: a minor unit apart from the axis's minimum, or a
    /// fifth of its step where it names none, and on a logarithmic one at each whole multiple of a power of the
    /// base up to the next, whatever its minor unit (PowerPoint 16, 2026-12-25). Closer than an axis could show
    /// them apart they are a damaged file's, as those of <see cref="Automatic"/> are.
    /// </summary>
    public List<double> MinorTicks(ChartAxis axis)
    {
        if (Logarithmic)
        {
            var ticks = Ticks();
            var logBase = axis.LogBase ?? Step;
            if (ticks.Count * logBase > mostMinorTicks)
            {
                return ticks;
            }

            // Ticks several powers apart have theirs in the last power before each
            var (factor, maximum) = (Step / logBase, Maximum * (1 + 1e-9));
            return
            [
                .. ticks.SelectMany(tick => Enumerable
                    .Range(1, (int) Math.Ceiling(logBase) - 1)
                    .Select(_ => tick * factor * _)
                    .Where(_ => _ > tick * (1 + 1e-9) && _ <= maximum)
                    .Prepend(tick))
            ];
        }

        var range = Maximum - Minimum;
        var unit = axis.MinorUnit is > 0 and var own && own * mostMinorTicks >= range ? own : Step / 5;
        var minimum = Minimum;
        var count = (int) Math.Min(range / unit + 1e-6, mostMinorTicks);
        return [.. Enumerable.Range(0, count + 1).Select(_ => minimum + _ * unit)];
    }
}
