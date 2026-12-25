/// <summary>
/// How many days there are between two dates, and how much of a year, by the five ways that Excel's functions of bonds go
/// by: 0 is the American one of months of 30 days, 1 the days there are, 2 the same of a year of 360, 3 of 365, and 4 is
/// Europe's of months of 30.
/// </summary>
static class DayCount
{
    public static double Days(DateTime from, DateTime to, int basis) =>
        basis switch
        {
            0 => American(from, to),
            4 => European(from, to),
            _ => (to - from).Days
        };

    public static double Years(DateTime from, DateTime to, int basis)
    {
        if (from > to)
        {
            (from, to) = (to, from);
        }

        return Days(from, to, basis) / Year(from, to, basis);
    }

    /// <summary>
    /// How many days a year has by a way of counting, which with the days there are is what the years have that two dates
    /// are in, or the one between them.
    /// </summary>
    public static double Year(DateTime from, DateTime to, int basis) =>
        basis switch
        {
            1 => Year(from, to),
            3 => 365,
            _ => 360
        };

    static double Year(DateTime from, DateTime to)
    {
        var isWithinOne = from.Year == to.Year ||
                          (from.Year + 1 == to.Year && (from.Month, from.Day).CompareTo((to.Month, to.Day)) >= 0);
        if (isWithinOne)
        {
            var isLeap = from.Year == to.Year
                ? DateTime.IsLeapYear(from.Year)
                : (DateTime.IsLeapYear(from.Year) && from < new DateTime(from.Year, 3, 1)) ||
                  (DateTime.IsLeapYear(to.Year) && to >= new DateTime(to.Year, 2, 29));
            return isLeap ? 366 : 365;
        }

        return (new DateTime(to.Year + 1, 1, 1) - new DateTime(from.Year, 1, 1)).Days / (to.Year - from.Year + 1d);
    }

    static double American(DateTime from, DateTime to)
    {
        var first = IsEndOfFebruary(from) ? 30 : Math.Min(from.Day, 30);
        var last = (IsEndOfFebruary(from) && IsEndOfFebruary(to)) || (to.Day == 31 && from.Day >= 30) ? 30 : to.Day;
        return Months(from, to) * 30 + last - first;
    }

    /// <summary>What DAYS360 gives, which goes otherwise about the end of February.</summary>
    public static double Thirty(DateTime from, DateTime to)
    {
        var first = IsEndOfFebruary(from) ? 30 : Math.Min(from.Day, 30);
        var last = to.Day == 31 && first == 30 ? 30 : to.Day;
        return Months(from, to) * 30 + last - first;
    }

    public static double European(DateTime from, DateTime to) =>
        Months(from, to) * 30 + Math.Min(to.Day, 30) - Math.Min(from.Day, 30);

    static int Months(DateTime from, DateTime to) =>
        (to.Year - from.Year) * 12 + to.Month - from.Month;

    static bool IsEndOfFebruary(DateTime date) =>
        date.Month == 2 && IsEndOfMonth(date);

    public static bool IsEndOfMonth(DateTime date) =>
        date.Day == DateTime.DaysInMonth(date.Year, date.Month);
}
