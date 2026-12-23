/// <summary>
/// A value axis's range and the step between its ticks, and how far along it a value stands. On a
/// logarithmic axis (<c>c:logBase</c>) the step is the factor from one tick to the next.
/// </summary>
readonly record struct ChartScale(double Minimum, double Maximum, double Step, bool Reversed = false, bool Logarithmic = false)
{
    /// <summary>
    /// Where the other axis crosses this one, and its bars stand: at 0, or at 1 on a logarithmic axis, or at
    /// the end of the axis nearest it.
    /// </summary>
    public double Origin => Math.Clamp(Logarithmic ? 1 : 0, Minimum, Maximum);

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
    /// A logarithmic axis over values from <paramref name="least"/>, the smallest over nothing, to
    /// <paramref name="greatest"/>. It runs from 1, or from the power of its base at or under a least value
    /// below 1, to the power at or over the greatest, with no room left past it. Its ticks are a base apart,
    /// or as many powers of it as set their labels 1.16 of their own size apart. Read off PowerPoint 16
    /// (2026-12-24): twelve decades on 130pt with 9pt labels are ticked every second one.
    /// </summary>
    public static ChartScale Powers(double least, double greatest, ChartAxis axis, double length, double room)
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
        else if (length > 0)
        {
            var skipped = Math.Ceiling(1.16 * room / length * range / Math.Log(logBase) - 1e-9);
            factor = Math.Pow(logBase, Math.Max(1, skipped));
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
}
