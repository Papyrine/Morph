using S = OfficeOpenXml.Spreadsheet;

/// <summary>
/// The day a workbook counts its date serials from (ECMA-376 §18.2.28, <c>workbookPr date1904</c>).
/// A serial means nothing without it: 44105 is 2020-10-01 in one and 2024-10-02 in the other.
/// </summary>
enum DateSystem
{
    /// <summary>
    /// Excel's default. Serial 1 is 1900-01-01, and 1900 is counted as a leap year, a bug kept from
    /// Lotus 1-2-3, so serial 60 is a 29 February 1900 that never happened.
    /// </summary>
    From1900,

    /// <summary>
    /// The default of early Excel for the Mac. Serial 0 is 1904-01-01, with no leap-year bug, and a
    /// negative value shows with a minus sign rather than as <c>#####</c>.
    /// </summary>
    From1904
}

/// <summary>A calendar day as Excel shows it, which in the 1900 system can be one no <see cref="DateTime"/> holds.</summary>
readonly record struct ExcelDay(int Year, int Month, int Day, DayOfWeek DayOfWeek);

/// <summary>
/// Converts between serials and dates in either <see cref="DateSystem"/>. The one place serials are
/// turned into dates, so the cell renderer, the charts and the formula engine agree on what a serial
/// is, the two days of the 1900 system that are not real dates included.
/// </summary>
static class ExcelSerials
{
    // OLE Automation day 0, two days before 1900-01-01: serial 61 (1900-03-01) on, a 1900 serial is
    // a day count from here, the phantom 29 February having used up the second day.
    static readonly DateTime oleEpoch = new(1899, 12, 30);
    static readonly DateTime epoch1904 = new(1904, 1, 1);

    /// <summary>The date system a workbook declares.</summary>
    public static DateSystem Read(WorkbookPart? workbookPart)
    {
        if (workbookPart?.Workbook?.WorkbookProperties?.Date1904?.Value == true)
        {
            return DateSystem.From1904;
        }

        return DateSystem.From1900;
    }

    /// <summary>
    /// The serial of the system's first real day: 1 (1900-01-01) in the 1900 system, whose day 0 is
    /// the 1900-01-00 Excel shows but no date reads as, and 0 (1904-01-01) in the 1904 system.
    /// </summary>
    public static double MinSerial(DateSystem system)
    {
        if (system == DateSystem.From1904)
        {
            return 0;
        }

        return 1;
    }

    /// <summary>
    /// The last whole serial a system holds, 9999-12-31. Excel shows a date past it as <c>#####</c>,
    /// and the date functions refuse one.
    /// </summary>
    public static double MaxSerial(DateSystem system)
    {
        if (system == DateSystem.From1904)
        {
            return 2_957_003;
        }

        return 2_958_465;
    }

    /// <summary>
    /// The serial of a date. A 1900 serial before 1 March 1900 is a day short of its day count,
    /// because the count includes the 29 February that never was.
    /// </summary>
    public static double ToSerial(DateTime date, DateSystem system)
    {
        if (system == DateSystem.From1904)
        {
            return (date - epoch1904).TotalDays;
        }

        var serial = (date - oleEpoch).TotalDays;
        if (serial < 61)
        {
            serial -= 1;
        }

        return serial;
    }

    /// <summary>
    /// A serial as a moment, to the whole millisecond, so a time typed as 10:30 reads back as 10:30
    /// and not 10:29:59.999. Serial 60 of the 1900 system has no <see cref="DateTime"/> and reads as
    /// 1900-03-01; <see cref="Day"/> gives the day Excel shows for it.
    /// </summary>
    public static DateTime ToDateTime(double serial, DateSystem system)
    {
        var origin = oleEpoch;
        if (system == DateSystem.From1904)
        {
            origin = epoch1904;
        }
        else if (serial < 61)
        {
            serial += 1;
        }

        return origin.AddMilliseconds(Math.Round(serial * 86_400_000));
    }

    /// <summary>
    /// The calendar day Excel shows for a whole serial. In the 1900 system serial 0 is
    /// 1900-01-00 and serial 60 is 1900-02-29, and the weekday runs on from the serial rather than
    /// from the calendar: Excel takes 1900-01-01 for a Sunday where it was a Monday, so every weekday
    /// before 1 March 1900 is one day early.
    /// </summary>
    public static ExcelDay Day(long days, DateSystem system)
    {
        if (system == DateSystem.From1904)
        {
            var date = epoch1904.AddDays(days);
            return new(date.Year, date.Month, date.Day, date.DayOfWeek);
        }

        // Serial 1 is a Sunday, and so every seventh one after it.
        var dayOfWeek = (DayOfWeek) ((days % 7 + 6) % 7);
        if (days == 0)
        {
            return new(1900, 1, 0, dayOfWeek);
        }

        if (days == 60)
        {
            return new(1900, 2, 29, dayOfWeek);
        }

        var day = oleEpoch.AddDays(days < 60 ? days + 1 : days);
        return new(day.Year, day.Month, day.Day, dayOfWeek);
    }

    /// <summary>
    /// The serial of a <c>t="d"</c> cell, which holds an ISO 8601 date, time or both rather than a
    /// serial. A time alone is a serial below 1, as Excel keeps a time with no date. False when the
    /// text is not a date.
    /// </summary>
    public static bool TryParseIso(string? text, DateSystem system, out double serial)
    {
        if (DateTime.TryParse(
                text,
                CultureInfo.InvariantCulture,
                DateTimeStyles.RoundtripKind | DateTimeStyles.NoCurrentDateDefault,
                out var date))
        {
            if (date.Date == DateTime.MinValue)
            {
                serial = date.TimeOfDay.TotalDays;
                return true;
            }

            serial = ToSerial(date, system);
            return true;
        }

        serial = 0;
        return false;
    }

    /// <summary>The serial of a cell's value: its number, or the ISO date of a <c>t="d"</c> cell.</summary>
    public static bool TryRead(S.Cell? cell, DateSystem system, out double serial)
    {
        var raw = cell?.CellValue?.Text;
        var type = cell?.DataType?.Value;
        if (type == S.CellValues.Date)
        {
            return TryParseIso(raw, system, out serial);
        }

        if ((type == null || type == S.CellValues.Number) &&
            double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out serial))
        {
            return true;
        }

        serial = 0;
        return false;
    }
}
