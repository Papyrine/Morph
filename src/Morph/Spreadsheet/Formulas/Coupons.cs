/// <summary>The dates a bond pays its interest on, so many a year back from one it is known to, and on from it.</summary>
/// <param name="from">The date it is known to pay on, as it does on the one it comes to its end.</param>
/// <param name="frequency">How often in a year it pays: 1, 2 or 4 times.</param>
/// <param name="basis">How days are counted (<see cref="DayCount"/>).</param>
readonly struct Coupons(DateTime from, int frequency, int basis)
{
    readonly int months = 12 / frequency;

    /// <summary>The date so many payments on, or back below 0. One at the end of its month has them all there.</summary>
    public DateTime At(int count)
    {
        var date = from.AddMonths(count * months);
        return DayCount.IsEndOfMonth(from) ? new(date.Year, date.Month, DateTime.DaysInMonth(date.Year, date.Month)) : date;
    }

    /// <summary>Which payment is the last by a date.</summary>
    public int Before(DateTime date)
    {
        var count = (int) Math.Floor(((date.Year - from.Year) * 12 + date.Month - from.Month) / (double) months) + 1;
        while (At(count) > date)
        {
            count--;
        }

        return count;
    }

    /// <summary>How many days there are from one payment to the next.</summary>
    public double Length(int count) =>
        basis switch
        {
            1 => (At(count + 1) - At(count)).Days,
            3 => 365d / frequency,
            _ => 360d / frequency
        };

    /// <summary>
    /// How many payments' worth there is between two dates, each part by the days of its own. One that is whole counts as
    /// one, unless it is asked for by its days too, and all can go by the days of one of them.
    /// </summary>
    public double Between(DateTime first, DateTime last, bool byDays = false, double? length = null)
    {
        var sum = 0d;
        for (var count = Before(first); At(count) < last; count++)
        {
            var (start, end) = (At(count), At(count + 1));
            sum += !byDays && start >= first && end <= last
                ? 1
                : DayCount.Days(start > first ? start : first, end < last ? end : last, basis) / (length ?? Length(count));
        }

        return sum;
    }
}
