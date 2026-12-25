static partial class FormulaFunctions
{
    static void RegisterDates(Action<FormulaFunction> add)
    {
        var each = Each(add);
        add(new("TODAY", 0, 0, _ => Number(Math.Floor(FormulaCoercion.ToSerial(_.Evaluator.Book.Now.Date, _.DateSystem))))
        {
            Volatile = true
        });
        add(new("NOW", 0, 0, _ => Number(FormulaCoercion.ToSerial(_.Evaluator.Book.Now, _.DateSystem)))
        {
            Volatile = true
        });
        each(new("DATE", 3, 3, Date));
        each(new("TIME", 3, 3, Time));
        each(new("YEAR", 1, 1, _ => DatePart(_, Year)));
        each(new("MONTH", 1, 1, _ => DatePart(_, Month)));
        each(new("DAY", 1, 1, _ => DatePart(_, Day)));
        each(new("HOUR", 1, 1, _ => TimePart(_, 3_600, 24)));
        each(new("MINUTE", 1, 1, _ => TimePart(_, 60, 60)));
        each(new("SECOND", 1, 1, _ => TimePart(_, 1, 60)));
        each(new("WEEKDAY", 1, 2, Weekday));
        add(Filled(Taking(new("WEEKNUM", 1, 2, WeekNumber), ArgumentKind.EachOfArray)));
        each(new("ISOWEEKNUM", 1, 1, IsoWeekNumber));
        add(Filled(Taking(new("EDATE", 2, 2, _ => MonthsOn(_, false)), ArgumentKind.EachOfArray)));
        add(Filled(Taking(new("EOMONTH", 2, 2, _ => MonthsOn(_, true)), ArgumentKind.EachOfArray)));
        each(new("DAYS", 2, 2, Days));
        each(new("DATEDIF", 3, 3, DateDifference));
        add(Placed(new("DAYS360", 2, 3, DaysOfThirty)));
        add(SeveralOf("YEARFRAC", 2, YearPart, 0));
        each(new("DATEVALUE", 1, 1, DateValue));
        each(new("TIMEVALUE", 1, 1, TimeValue));
        add(Filled(Taking(new("NETWORKDAYS", 2, 3, _ => NetworkDays(_, weekend, 2)), ArgumentKind.EachOfArray, ArgumentKind.EachOfArray, ArgumentKind.Whole)));
        add(Filled(Taking(new("WORKDAY", 2, 3, _ => WorkDay(_, weekend, 2)), ArgumentKind.EachOfArray, ArgumentKind.EachOfArray, ArgumentKind.Whole)));
        add(Filled(Taking(new("NETWORKDAYS.INTL", 2, 4, _ => DaysOff(_, out var error) is { } off ? NetworkDays(_, off, 3) : error), ArgumentKind.EachOfArray, ArgumentKind.EachOfArray, ArgumentKind.EachOfArray, ArgumentKind.Whole)));
        add(Filled(Taking(
            new("WORKDAY.INTL", 2, 4, _ =>
                DaysOff(_, out var error) is not { } off ? error :
                off.Contains(false) ? WorkDay(_, off, 3) :
                Error(FormulaError.Value)),
            ArgumentKind.EachOfArray,
            ArgumentKind.EachOfArray,
            ArgumentKind.EachOfArray,
            ArgumentKind.Whole)));
    }

    // Which days of the week are not worked, from Sunday on.
    static readonly bool[] weekend = [true, false, false, false, false, false, true];

    // The same as an argument has it: a number that stands for two days or one, or seven of 0 and 1 from Monday on.
    static bool[]? DaysOff(FunctionArguments args, out FormulaValue error)
    {
        error = Error(FormulaError.Value);
        var given = args.Scalar(2);
        if (given.IsText)
        {
            var text = given.Text;
            return text.Length == 7 && text.All(_ => _ is '0' or '1')
                ? [.. Enumerable.Range(0, 7).Select(_ => text[(_ + 6) % 7] == '1')]
                : null;
        }

        var number = args.IsMissing(2) ? Number(1) : args.Number(2);
        if (number.IsError)
        {
            error = number;
            return null;
        }

        var which = (int) Math.Clamp(Math.Truncate(number.Number), -1, 99);
        switch (which)
        {
            case >= 1 and <= 7:
                return [.. Enumerable.Range(0, 7).Select(_ => _ == (which + 5) % 7 || _ == (which + 6) % 7)];
            case >= 11 and <= 17:
                return [.. Enumerable.Range(0, 7).Select(_ => _ == which - 11)];
            default:
                error = Error(FormulaError.Number);
                return null;
        }
    }

    // As the last place says by Europe's way, or else by America's.
    static FormulaValue DaysOfThirty(FunctionArguments args)
    {
        var first = Serial(args, 0, out var start);
        if (first.IsError)
        {
            return first;
        }

        var last = Serial(args, 1, out var end);
        var isEuropean = args.Boolean(2, false);
        if (last.IsError ||
            isEuropean.IsError)
        {
            return last.IsError ? last : isEuropean;
        }

        return Number(isEuropean.Boolean ? DayCount.European(start, end) : DayCount.Thirty(start, end));
    }

    static FormulaValue YearPart(double[] numbers, DateSystem system)
    {
        var basis = Math.Truncate(numbers[2]);
        return OfSerial(numbers[0], system) is { } start && OfSerial(numbers[1], system) is { } end && basis is >= 0 and <= 4
            ? Number(DayCount.Years(start, end, (int) basis))
            : Error(FormulaError.Number);
    }

    // A serial argument as a date; before day 0 or past 9999 it is #NUM!.
    static FormulaValue Serial(FunctionArguments args, int index, out DateTime date)
    {
        date = default;
        var number = args.Number(index);
        if (number.IsError)
        {
            return number;
        }

        if (number.Number < 0 ||
            number.Number >= ExcelSerials.MaxSerial(args.DateSystem) + 1)
        {
            return Error(FormulaError.Number);
        }

        date = FormulaCoercion.FromSerial(number.Number, args.DateSystem);
        return number;
    }

    static FormulaValue Date(FunctionArguments args)
    {
        var year = Integer(args, 0, 0);
        if (year.IsError)
        {
            return year;
        }

        var month = Integer(args, 1, 0);
        if (month.IsError)
        {
            return month;
        }

        var day = Integer(args, 2, 0);
        if (day.IsError)
        {
            return day;
        }

        // A year under 1900 is counted from 1900, as Excel counts it: DATE(24, 1, 1) is 1924.
        var y = year.Number;
        if (y < 1900)
        {
            y += 1900;
        }

        if (y is < 1900 or > 9999)
        {
            return Error(FormulaError.Number);
        }

        // The days are counted on from the month's first as serials, which run through the 29 February 1900
        // Excel counts: DATE(1900, 2, 29) is 60, and DATE(1900, 1, 61) 61. A count past a short is the
        // largest one, whichever way it is past.
        var days = day.Number is < short.MinValue or > short.MaxValue ? short.MaxValue : day.Number;
        if (MonthStart((int) y, month.Number, args.DateSystem) is not { } start ||
            start < ExcelSerials.MinSerial(args.DateSystem))
        {
            return Error(FormulaError.Number);
        }

        var serial = start + days - 1;
        if (serial < 0 ||
            serial > ExcelSerials.MaxSerial(args.DateSystem))
        {
            return Error(FormulaError.Number);
        }

        return Number(serial);
    }

    // The serial of the first of a month, counted on or back from January of a year; null before 1900 or
    // after 9999. In the 1904 system it can be negative, 1900 being a leap year there too: its January
    // starts at -1461.
    static double? MonthStart(int year, double month, DateSystem dateSystem)
    {
        var months = year * 12 + month - 1;
        if (months is < 1900 * 12 or >= 10_000 * 12)
        {
            return null;
        }

        var start = ExcelSerials.ToSerial(new((int) months / 12, (int) months % 12 + 1, 1), DateSystem.From1900);
        if (dateSystem == DateSystem.From1904)
        {
            return start - 1_462;
        }

        return start;
    }

    static FormulaValue Time(FunctionArguments args)
    {
        var hour = Integer(args, 0, 0);
        if (hour.IsError)
        {
            return hour;
        }

        var minute = Integer(args, 1, 0);
        if (minute.IsError)
        {
            return minute;
        }

        var second = Integer(args, 2, 0);
        if (second.IsError)
        {
            return second;
        }

        var total = hour.Number * 3_600 + minute.Number * 60 + second.Number;
        if (total < 0)
        {
            return Error(FormulaError.Number);
        }

        // Only the time of day: TIME(25, 0, 0) is 1:00.
        return Number(total % 86_400 / 86_400);
    }

    // The day Excel shows for a serial argument, which in the 1900 system can be 1900-01-00
    // (serial 0) or 1900-02-29 (serial 60), neither of them a DateTime.
    static FormulaValue DatePart(FunctionArguments args, Func<ExcelDay, int> part)
    {
        var serial = Serial(args, 0, out _);
        if (serial.IsError)
        {
            return serial;
        }

        return Number(part(ExcelSerials.Day((long) Math.Floor(serial.Number), args.DateSystem)));
    }

    static int Year(ExcelDay day) => day.Year;

    static int Month(ExcelDay day) => day.Month;

    static int Day(ExcelDay day) => day.Day;

    static FormulaValue TimePart(FunctionArguments args, int seconds, int modulus)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        if (number.Number < 0)
        {
            return Error(FormulaError.Number);
        }

        var ofDay = Math.Round((number.Number - Math.Floor(number.Number)) * 86_400);
        return Number(Math.Floor(ofDay / seconds) % modulus);
    }

    static FormulaValue Weekday(FunctionArguments args)
    {
        var serial = Serial(args, 0, out _);
        if (serial.IsError)
        {
            return serial;
        }

        var kind = args.Count < 2 ? Number(1) : Integer(args, 1, 0);
        if (kind.IsError)
        {
            return kind;
        }

        // Sunday 0 to Saturday 6, as Excel counts it: from the serial, so before 1 March 1900 a day
        // earlier than the calendar's (ExcelSerials.Day).
        var day = (int) ExcelSerials.Day((long) Math.Floor(serial.Number), args.DateSystem).DayOfWeek;
        switch ((int) kind.Number)
        {
            case 1 or 17:
                return Number(day + 1);
            case 2 or 11:
                return Number((day + 6) % 7 + 1);
            case 3:
                return Number((day + 6) % 7);
            case >= 12 and <= 16:
                // 12 starts the week on Tuesday, 16 on Saturday.
                var start = (int) kind.Number - 10;
                return Number((day - start + 7) % 7 + 1);
            default:
                return Error(FormulaError.Number);
        }
    }

    static FormulaValue WeekNumber(FunctionArguments args)
    {
        var serial = Serial(args, 0, out var date);
        if (serial.IsError)
        {
            return serial;
        }

        var kind = Integer(args, 1, 1);
        if (kind.IsError)
        {
            return kind;
        }

        int first;
        switch ((int) kind.Number)
        {
            case 1 or 17:
                first = 0;
                break;
            case 2 or 11:
                first = 1;
                break;
            case >= 12 and <= 16:
                first = (int) kind.Number - 10;
                break;
            case 21:
                return Number(IsoWeekOf(serial.Number, date, args.DateSystem));
            default:
                return Error(FormulaError.Number);
        }

        // 1900 begins on a Sunday in Excel, and has a 29th of February and a day before its first.
        var isFirst = args.DateSystem == DateSystem.From1900 && serial.Number < 367;
        var day = isFirst ? (int) serial.Number : date.DayOfYear;
        var january = isFirst ? DayOfWeek.Sunday : new DateTime(date.Year, 1, 1).DayOfWeek;
        var offset = ((int) january - first + 7) % 7;
        return Number(Math.Floor((day - 1 + offset) / 7d) + 1);
    }

    static FormulaValue IsoWeekNumber(FunctionArguments args)
    {
        var serial = Serial(args, 0, out var date);
        if (serial.IsError)
        {
            return serial;
        }

        return Number(IsoWeekOf(serial.Number, date, args.DateSystem));
    }

    // The week that a day's Thursday is in, before March 1900 by the days of the week Excel has: its 1st of January is
    // a Sunday, and in the last week of the year before.
    static int IsoWeekOf(double serial, DateTime date, DateSystem system)
    {
        if (system != DateSystem.From1900 ||
            serial >= 61)
        {
            return ISOWeek.GetWeekOfYear(date);
        }

        var day = (int) serial;
        var week = (day - ((day + 5) % 7 + 1) + 10) / 7;
        return week == 0 ? 52 : week;
    }

    static FormulaValue MonthsOn(FunctionArguments args, bool endOfMonth)
    {
        var serial = Serial(args, 0, out _);
        if (serial.IsError)
        {
            return serial;
        }

        var months = Integer(args, 1, 0);
        if (months.IsError)
        {
            return months;
        }

        // From the day Excel shows, which in the 1900 system can be the 0th of January or the 29th of
        // February, but to a day the calendar has: EDATE(31, 1) is 28 February 1900.
        var day = ExcelSerials.Day((long) Math.Floor(serial.Number), args.DateSystem);
        if (MonthStart(day.Year, day.Month + months.Number, args.DateSystem) is not { } start)
        {
            return Error(FormulaError.Number);
        }

        var moved = (int) (day.Year * 12 + day.Month - 1 + months.Number);
        var last = DateTime.DaysInMonth(moved / 12, moved % 12 + 1);
        if (endOfMonth)
        {
            return Number(start + last - 1);
        }

        return Number(start + Math.Min(day.Day, last) - 1);
    }

    static FormulaValue Days(FunctionArguments args)
    {
        var end = args.Number(0);
        if (end.IsError)
        {
            return end;
        }

        var start = args.Number(1);
        if (start.IsError)
        {
            return start;
        }

        return Number(Math.Floor(end.Number) - Math.Floor(start.Number));
    }

    static FormulaValue DateDifference(FunctionArguments args)
    {
        var first = Serial(args, 0, out var start);
        if (first.IsError)
        {
            return first;
        }

        var second = Serial(args, 1, out var end);
        if (second.IsError)
        {
            return second;
        }

        var unit = args.Text(2);
        if (unit.IsError)
        {
            return unit;
        }

        if (end < start)
        {
            return Error(FormulaError.Number);
        }

        start = start.Date;
        end = end.Date;
        var months = (end.Year - start.Year) * 12 + end.Month - start.Month;
        if (end.Day < start.Day)
        {
            months--;
        }

        switch (unit.Text.ToUpperInvariant())
        {
            case "D":
                return Number((end - start).TotalDays);
            case "M":
                return Number(months);
            case "Y":
                return Number(months / 12);
            case "YM":
                return Number(months % 12);
            case "MD":
                var anchor = start.AddMonths(months);
                return Number((end - anchor).TotalDays);
            case "YD":
                var sameYear = start.AddYears(months / 12);
                return Number((end - sameYear).TotalDays);
            default:
                return Error(FormulaError.Number);
        }
    }

    static FormulaValue DateValue(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        // The day of whatever VALUE reads: a time alone is day 0, and 25:00 day 1.
        if (FormulaCoercion.ParseDate(text.Text, args.DateSystem) is { } serial)
        {
            return Number(Math.Floor(serial));
        }

        return Error(FormulaError.Value);
    }

    static FormulaValue TimeValue(FunctionArguments args)
    {
        var text = args.Text(0);
        if (text.IsError)
        {
            return text;
        }

        if (FormulaCoercion.ParseDate(text.Text, args.DateSystem) is { } serial)
        {
            return Number(serial - Math.Floor(serial));
        }

        return Error(FormulaError.Value);
    }

    static HashSet<double> Holidays(FunctionArguments args, int index, out FormulaValue error)
    {
        error = default;
        var holidays = new HashSet<double>();
        if (args.IsMissing(index))
        {
            return holidays;
        }

        foreach (var value in args.Array(index))
        {
            if (value.IsBlank)
            {
                continue;
            }

            var number = value.IsBoolean ? Error(FormulaError.Value) : FormulaCoercion.ToNumber(value, args.DateSystem);
            if (number.IsError)
            {
                error = number;
                break;
            }

            holidays.Add(Math.Floor(number.Number));
        }

        return holidays;
    }

    // Whether a day is not worked. The days of the week run on from the first there is, which is a Sunday to Excel, and a
    // Friday where the days are counted from 1904.
    static bool IsOff(double serial, bool[] off, DateSystem system) =>
        off[((int) serial + (system == DateSystem.From1904 ? 5 : 6)) % 7];

    // A day given to a function of working days, which takes no logical.
    static FormulaValue Day(FunctionArguments args, int index)
    {
        if (args.Scalar(index).IsBoolean)
        {
            return Error(FormulaError.Value);
        }

        var serial = Serial(args, index, out _);
        return serial.IsError ? serial : Number(Math.Floor(serial.Number));
    }

    static FormulaValue NetworkDays(FunctionArguments args, bool[] off, int excepted)
    {
        var first = Day(args, 0);
        var last = Day(args, 1);
        if (first.IsError ||
            last.IsError)
        {
            return first.IsError ? first : last;
        }

        var holidays = Holidays(args, excepted, out var error);
        if (error.IsError)
        {
            return error;
        }

        var (start, end) = (Math.Min(first.Number, last.Number), Math.Max(first.Number, last.Number));
        var count = 0;
        for (var day = start; day <= end; day++)
        {
            if (!IsOff(day, off, args.DateSystem) &&
                !holidays.Contains(day))
            {
                count++;
            }
        }

        return Number(first.Number > last.Number ? -count : count);
    }

    static FormulaValue WorkDay(FunctionArguments args, bool[] off, int excepted)
    {
        var first = Day(args, 0);
        var days = args.Scalar(1).IsBoolean ? Error(FormulaError.Value) : Integer(args, 1, 0);
        if (first.IsError ||
            days.IsError)
        {
            return first.IsError ? first : days;
        }

        var holidays = Holidays(args, excepted, out var error);
        if (error.IsError)
        {
            return error;
        }

        var step = Math.Sign(days.Number);
        var remaining = Math.Abs(days.Number);
        var day = first.Number;
        while (remaining > 0)
        {
            day += step;
            if (day < 0 ||
                day > ExcelSerials.MaxSerial(args.DateSystem))
            {
                return Error(FormulaError.Number);
            }

            if (!IsOff(day, off, args.DateSystem) &&
                !holidays.Contains(day))
            {
                remaining--;
            }
        }

        return Number(day);
    }
}
