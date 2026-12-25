/// <summary>
/// The date/time half of <see cref="NumberFormat"/>.
///
/// The one genuine ambiguity in the format language lives here: <c>m</c> is BOTH the month token and
/// the minute token, and which it is depends on position — a month unless it is the first after an
/// hour or a second, whatever stands between, or the next token is a second. <c>mm/dd/yy</c> is a
/// date; <c>hh:mm:ss</c> holds a minute in the middle; and <c>m/d/yy h:mm</c> contains one of each.
/// Read off Excel over some 60 codes (2026-12-24): <c>h"h"mm</c>, <c>h/mm</c> and <c>h AM/PM mm</c>
/// all hold a minute, and so does the mm of <c>hh dd/mm/yyyy</c>, while a second m is a month
/// (<c>h:mm dd/mm</c>, <c>h:mm mm</c>) and three or more always are.
/// </summary>
static partial class NumberFormat
{
    // A date Excel cannot show — a negative one in the 1900 system, or one past 9999-12-31 — fills
    // its cell with # (HashFill), as many as the cell's width holds.
    static string FormatDateTime(double serial, string body, DateSystem dateSystem)
    {
        var limit = ExcelSerials.MaxSerial(dateSystem) + 1;
        if (serial < 0)
        {
            // The 1904 system shows a negative date or time with a minus sign, which is why a sheet
            // that has to show negative times is switched to it; the 1900 system cannot show one.
            if (dateSystem == DateSystem.From1904 &&
                -serial < limit)
            {
                return "-" + FormatDateTime(-serial, body, dateSystem);
            }

            return HashFill;
        }

        if (serial >= limit)
        {
            return HashFill;
        }

        var fractionDigits = SecondFractionDigits(body);
        var moment = ToMoment(serial, dateSystem, fractionDigits);
        var twelveHour = HasAmPm(body);
        var names = DateNames.English;

        // An hour or a second makes the next m a minute, once: hh"h"mm"m", and mm in hh dd/mm/yyyy too
        var minuteDue = false;
        var minuteShown = false;
        var result = new StringBuilder();

        // A fraction of a second is written only straight after the seconds: "ss.00", "[ss].0".
        var afterSeconds = false;

        for (var i = 0; i < body.Length; i++)
        {
            var ch = body[i];

            if (ch == '.' &&
                afterSeconds &&
                i + 1 < body.Length &&
                body[i + 1] == '0')
            {
                var zeros = 1;
                while (i + 1 + zeros < body.Length &&
                       body[i + 1 + zeros] == '0')
                {
                    zeros++;
                }

                result.Append('.').Append(Fraction(moment, fractionDigits, zeros));
                i += zeros;
                afterSeconds = false;
                continue;
            }

            afterSeconds = false;

            switch (ch)
            {
                case '"':
                    var close = body.IndexOf('"', i + 1);
                    if (close < 0)
                    {
                        return result.ToString();
                    }

                    result.Append(body.AsSpan((i + 1)..close));
                    i = close;
                    continue;

                case '\\' when i + 1 < body.Length:
                    result.Append(body[++i]);
                    continue;

                case '_' when i + 1 < body.Length:
                    result.Append(' ');
                    i++;
                    continue;

                case '*' when i + 1 < body.Length:
                    result.Append(FillMark);
                    i++;
                    continue;

                case '[':
                    var end = body.IndexOf(']', i);
                    if (end < 0)
                    {
                        return result.ToString();
                    }

                    // [h] / [mm] / [s] are elapsed totals rather than clock components, so they are
                    // not wrapped: 30 hours stays 30, not 6. A locale group prints its currency symbol
                    // and names the language of what follows, [$-409] printing nothing.
                    var inner = body[(i + 1)..end];
                    if (IsElapsed(inner))
                    {
                        result.Append(Elapsed(inner, serial, fractionDigits));
                        afterSeconds = inner is ['s' or 'S', ..];
                        minuteDue |= inner is ['h' or 'H', ..];
                    }
                    else if (LocaleGroup.Read(inner) is {Symbol: var symbol, Locale: var locale} group &&
                             symbol.Length + locale.Length > 0)
                    {
                        result.Append(symbol);
                        names = group.Names();
                    }

                    i = end;
                    continue;
            }

            var run = RunLength(body, i, out var token);
            switch (token)
            {
                case 'y':
                    result.Append(run <= 2
                        ? (moment.Year % 100).ToString("D2", CultureInfo.InvariantCulture)
                        : moment.Year.ToString("D4", CultureInfo.InvariantCulture));
                    break;

                case 'm' when run <= 2 && (minuteDue && !minuteShown || PrecedesSecond(body, i + run)):
                    result.Append(moment.Minute.ToString(run == 2 ? "D2" : "D1", CultureInfo.InvariantCulture));
                    minuteShown = true;
                    break;

                case 'm':
                    result.Append(Month(moment.Month, run, names));
                    break;

                case 'd':
                    result.Append(run switch
                    {
                        1 => moment.Day.ToString(CultureInfo.InvariantCulture),
                        2 => moment.Day.ToString("D2", CultureInfo.InvariantCulture),
                        3 => names.ShortDays[(int) moment.DayOfWeek],
                        _ => names.LongDays[(int) moment.DayOfWeek]
                    });
                    break;

                // The year by its era, which is the plain year in every calendar but Japan's, and the
                // Buddhist year; an era's name (g) is nothing outside Japan
                case 'e':
                    result.Append(moment.Year.ToString("D4", CultureInfo.InvariantCulture));
                    break;

                case 'b':
                    result.Append(run <= 2
                        ? ((moment.Year + 543) % 100).ToString("D2", CultureInfo.InvariantCulture)
                        : (moment.Year + 543).ToString("D4", CultureInfo.InvariantCulture));
                    break;

                case 'g':
                    break;

                case 'h':
                    minuteDue = true;
                    var hour = twelveHour ? ToTwelveHour(moment.Hour) : moment.Hour;
                    result.Append(hour.ToString(run >= 2 ? "D2" : "D1", CultureInfo.InvariantCulture));
                    break;

                case 's':
                    minuteDue = true;
                    result.Append(moment.Second.ToString(run >= 2 ? "D2" : "D1", CultureInfo.InvariantCulture));
                    afterSeconds = true;
                    break;

                case 'a':
                    // Written as the code writes it: AM/PM, am/pm, A/P or a/p. "AM/PM" is five
                    // characters with the evening half after the slash, "A/P" three.
                    var morning = moment.Hour < 12;
                    if (run == 5)
                    {
                        result.Append(morning ? body.AsSpan(i, 2) : body.AsSpan(i + 3, 2));
                    }
                    else
                    {
                        result.Append(morning ? body[i] : body[i + 2]);
                    }

                    break;

                default:
                    result.Append(ch);
                    run = 1;
                    break;
            }

            i += run - 1;
        }

        return result.ToString();
    }

    /// <summary>
    /// A serial's day, as <see cref="ExcelSerials.Day"/> gives it (the 29 February 1900 the 1900
    /// system counts included), and its time of day, rounded to the fraction of a second the code
    /// shows. The rounding is done before the day is taken, so 23:59:59.6 shown to the second
    /// is midnight of the next day, as Excel shows it.
    /// </summary>
    static Moment ToMoment(double serial, DateSystem dateSystem, int fractionDigits)
    {
        var scale = Scale(fractionDigits);
        var unitsPerDay = 86_400 * scale;
        // A half rounds up, as Excel's does: half a second shown to the second is 00:00:01
        var units = (long) Math.Round(serial * unitsPerDay, MidpointRounding.AwayFromZero);
        var day = ExcelSerials.Day(units / unitsPerDay, dateSystem);
        var time = units % unitsPerDay;
        var seconds = time / scale;
        return new(day, (int) (seconds / 3_600), (int) (seconds / 60 % 60), (int) (seconds % 60), time % scale);
    }

    /// <summary>
    /// A moment as a format shows it. <see cref="Fraction"/> is in units of the code's finest
    /// fraction of a second: hundredths for <c>ss.00</c>.
    /// </summary>
    readonly record struct Moment(ExcelDay Date, int Hour, int Minute, int Second, long Fraction)
    {
        public int Year => Date.Year;
        public int Month => Date.Month;
        public int Day => Date.Day;
        public DayOfWeek DayOfWeek => Date.DayOfWeek;
    }

    static long Scale(int fractionDigits)
    {
        var scale = 1L;
        for (var i = 0; i < fractionDigits; i++)
        {
            scale *= 10;
        }

        return scale;
    }

    /// <summary>
    /// The most digits of a second the code shows: the zeros after a <c>.</c> that follows a seconds
    /// token. Excel goes to thousandths.
    /// </summary>
    static int SecondFractionDigits(string body)
    {
        var digits = 0;
        for (var i = 0; i < body.Length - 1; i++)
        {
            if (char.ToLowerInvariant(body[i]) is not ('s' or ']') ||
                body[i + 1] != '.')
            {
                continue;
            }

            if (body[i] == ']' &&
                body.LastIndexOf('[', i) is var open &&
                (open < 0 || body.AsSpan(open + 1, i - open - 1) is not ['s' or 'S', ..]))
            {
                continue;
            }

            var zeros = 0;
            while (i + 2 + zeros < body.Length &&
                   body[i + 2 + zeros] == '0')
            {
                zeros++;
            }

            digits = Math.Max(digits, zeros);
        }

        return Math.Min(digits, 3);
    }

    /// <summary>The fraction of a second to <paramref name="zeros"/> digits, from a moment rounded to <paramref name="fractionDigits"/>.</summary>
    static string Fraction(Moment moment, int fractionDigits, int zeros)
    {
        var shown = Math.Min(zeros, fractionDigits);
        var value = moment.Fraction / Scale(fractionDigits - shown);
        var text = shown == 0 ? string.Empty : value.ToString(new('0', shown), CultureInfo.InvariantCulture);
        return text.PadRight(zeros, '0');
    }

    static string Elapsed(string token, double serial, int fractionDigits)
    {
        var lower = token.ToLowerInvariant();
        var digits = lower.Length;

        // Whole seconds of the time rounded as the clock components are, so "[h]:mm:ss.0" and
        // "h:mm:ss.0" carry over at the same tenth.
        var scale = Scale(fractionDigits);
        var totalSeconds = Math.Floor(Math.Round(serial * 86_400 * scale, MidpointRounding.AwayFromZero) / scale);

        var value = lower[0] switch
        {
            'h' => Math.Floor(totalSeconds / 3600),
            'm' => Math.Floor(totalSeconds / 60),
            's' => totalSeconds,
            _ => 0
        };

        return ((long) value).ToString(new('0', Math.Max(1, digits)), CultureInfo.InvariantCulture);
    }

    static string Month(int month, int run, DateNames names) =>
        run switch
        {
            1 => month.ToString(CultureInfo.InvariantCulture),
            2 => month.ToString("D2", CultureInfo.InvariantCulture),
            3 => names.ShortMonths[month - 1],
            5 => names.LongMonths[month - 1][..1],
            _ => names.LongMonths[month - 1]
        };

    /// <summary>
    /// Whether a code shows a day, or the month or the year of one, in any of its sections: Excel takes the values of
    /// such a one for dates. A time of day alone is none.
    /// </summary>
    public static bool ShowsDay(string formatCode) =>
        Split(formatCode).Exists(_ => HoldsDay(_.Body));

    static bool HoldsDay(string body) =>
        IsDateTime(body) &&
        DateTokens(body).Any(_ => _);

    // The tokens of a date code, each by whether it is of a day, a month or a year rather than of a time.
    static IEnumerable<bool> DateTokens(string body)
    {
        var minuteDue = false;
        var minuteShown = false;
        var next = 0;
        foreach (var (ch, index) in Bare(body))
        {
            if (index < next)
            {
                continue;
            }

            if (ch == '[')
            {
                if (IsElapsed(body.AsSpan((index + 1)..body.IndexOf(']', index))))
                {
                    minuteDue |= body[index + 1] is 'h' or 'H';
                    yield return false;
                }

                continue;
            }

            var run = RunLength(body, index, out var token);
            next = index + run;
            switch (token)
            {
                case 'd' or 'y' or 'e' or 'g':
                    yield return true;
                    break;
                case 'h' or 's':
                    minuteDue = true;
                    yield return false;
                    break;
                case 'm' when run <= 2 && (minuteDue && !minuteShown || PrecedesSecond(body, next)):
                    minuteShown = true;
                    yield return false;
                    break;
                case 'm':
                    yield return true;
                    break;
            }
        }
    }

    /// <summary>Whether the next token of a date code, from <paramref name="index"/>, is a second.</summary>
    static bool PrecedesSecond(string body, int index)
    {
        foreach (var (ch, at) in Bare(body[index..]))
        {
            if (ch == '[')
            {
                if (body[index + at + 1] is 's' or 'S')
                {
                    return true;
                }
            }
            else if (char.ToLowerInvariant(ch) is var token and ('y' or 'm' or 'd' or 'h' or 's' or 'e' or 'b' or 'g'))
            {
                return token == 's';
            }
        }

        return false;
    }

    static bool HasAmPm(string body) =>
        body.Contains("AM/PM", StringComparison.OrdinalIgnoreCase) ||
        body.Contains("A/P", StringComparison.OrdinalIgnoreCase);

    static int ToTwelveHour(int hour)
    {
        var wrapped = hour % 12;
        if (wrapped == 0)
        {
            return 12;
        }

        return wrapped;
    }

    /// <summary>
    /// Length of the run of the same token character starting at <paramref name="index"/>, with
    /// <c>AM/PM</c> collapsed to a single 'a' token.
    /// </summary>
    static int RunLength(string body, int index, out char token)
    {
        var ch = char.ToLowerInvariant(body[index]);
        if (ch is 'a' &&
            body.Length - index >= 5 &&
            body.AsSpan(index, 5).Equals("AM/PM", StringComparison.OrdinalIgnoreCase))
        {
            token = 'a';
            return 5;
        }

        if (ch is 'a' &&
            body.Length - index >= 3 &&
            body.AsSpan(index, 3).Equals("A/P", StringComparison.OrdinalIgnoreCase))
        {
            token = 'a';
            return 3;
        }

        if (ch is not ('y' or 'm' or 'd' or 'h' or 's' or 'e' or 'b' or 'g'))
        {
            token = ch;
            return 1;
        }

        token = ch;
        var run = 1;
        while (index + run < body.Length &&
               char.ToLowerInvariant(body[index + run]) == ch)
        {
            run++;
        }

        return run;
    }
}
