/// <summary>
/// A date and a time read from text the way Excel reads one typed into a cell, in the order American English has them.
///
/// A date is two parts or three, with a <c>/</c>, a <c>-</c> or spaces between them, or nothing beside a month's name,
/// which can be cut short to three letters. Two are a day of this year (<c>1/2</c>, <c>Jan 2</c>, <c>2Jan</c>) and, where
/// the month has no such day, a month of a year: <c>1/32</c> is January 1932, and so is <c>2/29</c> February 2029 in a year
/// that has none. Three are <c>1/2/2024</c>, <c>2024-1-2</c>, <c>2-Jan-2024</c> or <c>Jan 2, 2024</c>. A year has two digits,
/// from 1930 to 2029, or four.
///
/// What Excel makes of each is in <c>TypedDateTests</c>.
/// </summary>
static class DateText
{
    // Longer than any date and time, spaces between them included, so a paragraph is not searched for one.
    const int longest = 64;

    static readonly string[] months =
    [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December"
    ];

    /// <summary>
    /// A date, a time or both; null when it is neither. The two stand apart, in either order, and are added together:
    /// <c>2024/1/31 25:00</c> is one o'clock the day after. A time that comes first can have a mark after it, whether or
    /// not a date follows: <c>1:00 - 1/2</c>, <c>3 PM-</c>.
    /// </summary>
    public static TypedDate? Read(CharSpan text, DateReading reading)
    {
        var trimmed = text.Trim();
        if (trimmed.Length is < 2 or > longest ||
            !trimmed.ContainsAnyInRange('0', '9'))
        {
            return null;
        }

        if ((Time(trimmed) ?? Day(trimmed, reading)) is { } alone)
        {
            return alone;
        }

        for (var index = 1; index < trimmed.Length; index++)
        {
            var before = trimmed[..index];
            var after = trimmed[index..];
            if (after[0] == ' ' &&
                Time(after) is { } time &&
                Day(before, reading) is { } day)
            {
                return Together(day, time);
            }

            // Not in the middle of a word or a number.
            if (!char.IsAsciiLetterOrDigit(before[^1]) ||
                (char.IsAsciiDigit(before[^1]) && char.IsAsciiDigit(after[0])) ||
                (char.IsAsciiLetter(before[^1]) && char.IsAsciiLetter(after[0])) ||
                Time(before) is not { } first)
            {
                continue;
            }

            var mark = Mark(ref after);
            if (after.Length == 0)
            {
                return mark == '/' ? first : null;
            }

            if (Day(after, reading) is { } second)
            {
                return Together(second, first);
            }
        }

        return null;
    }

    // To the tenth of a second where that is written, and as a plain number once the hours, minutes or seconds are more
    // than a clock has.
    static TypedDate Together(TypedDate day, TypedDate time)
    {
        var format = time.Format switch
        {
            47 => 47,
            0 or 46 => 0,
            _ => 22
        };
        return new(day.Serial + time.Serial, format);
    }

    /// <summary>
    /// A time, in days: <c>6:00</c>, <c>1:30:15.5</c>, <c>1 PM</c>; null when it is not one. Hours past a day, or minutes
    /// or seconds past an hour or a minute, count for what they come to (<c>25:00</c> is a day and an hour, <c>1:60</c>
    /// two hours), but not two of them at once, up to four digits of each and short of ten thousand hours; and with AM or
    /// PM the time is a clock's. Two fields and a fraction are minutes and seconds: <c>1:30.5</c>.
    /// </summary>
    static TypedDate? Time(CharSpan text)
    {
        var rest = text.Trim();
        if (rest.Length == 0 ||
            !char.IsAsciiDigit(rest[0]))
        {
            return null;
        }

        var half = -1;
        var space = rest.LastIndexOf(' ');
        if (space > 0)
        {
            var last = rest[(space + 1)..];
            if (last.Equals("AM", StringComparison.OrdinalIgnoreCase) ||
                last.Equals("A", StringComparison.OrdinalIgnoreCase))
            {
                half = 0;
            }
            else if (last.Equals("PM", StringComparison.OrdinalIgnoreCase) ||
                     last.Equals("P", StringComparison.OrdinalIgnoreCase))
            {
                half = 12;
            }

            if (half >= 0)
            {
                rest = rest[..space].TrimEnd();
            }
        }

        // One field more than a time has, for a time with too many to show itself.
        Span<Range> ranges = stackalloc Range[4];
        Span<int> fields = stackalloc int[3];
        var count = rest.Split(ranges, ':');
        if (count > 3 ||
            (count == 1 && half < 0))
        {
            return null;
        }

        var thousandths = 0;
        var hasFraction = false;
        var hasSeconds = count == 3;
        for (var index = 0; index < count; index++)
        {
            var field = rest[ranges[index]].Trim();
            var point = field.IndexOf('.');
            if (point >= 0)
            {
                var fraction = field[(point + 1)..];
                if (index == 0 ||
                    index < count - 1 ||
                    fraction.ContainsAnyExceptInRange('0', '9'))
                {
                    return null;
                }

                field = field[..point];
                hasFraction = fraction.Length > 0;
                for (var digit = 0; digit < 3; digit++)
                {
                    thousandths = thousandths * 10 + (digit < fraction.Length ? fraction[digit] - '0' : 0);
                }

                // To the nearest thousandth of a second, which is as fine as a time typed goes.
                if (fraction.Length > 3 &&
                    fraction[3] >= '5')
                {
                    thousandths++;
                }
            }
            else if (field.Length == 0 &&
                     index > 0 &&
                     index == count - 1 &&
                     half < 0)
            {
                // "6:" is six o'clock.
                hasSeconds = false;
                break;
            }

            if (field.Length is 0 or > 4 ||
                (field.Length > 2 && field[0] == '0') ||
                field.ContainsAnyExceptInRange('0', '9'))
            {
                return null;
            }

            fields[index] = int.Parse(field, CultureInfo.InvariantCulture);
        }

        if (count == 2 &&
            hasFraction)
        {
            fields[2] = fields[1];
            fields[1] = fields[0];
            fields[0] = 0;
        }

        if (half >= 0)
        {
            if (fields[0] > 12 ||
                fields[1] > 59 ||
                fields[2] > 59)
            {
                return null;
            }

            fields[0] = fields[0] % 12 + half;
        }

        var isLong = fields[0] > 23;
        var isOver = fields[1] > 59 || fields[2] > 59;
        var seconds = fields[0] * 3_600 + fields[1] * 60 + fields[2];
        if (seconds >= 36_000_000 ||
            (isLong && isOver) ||
            (fields[1] > 59 && fields[2] > 59))
        {
            return null;
        }

        return new((seconds + thousandths / 1_000d) / 86_400, Format());

        int Format()
        {
            if (hasFraction)
            {
                return 47;
            }

            // A length of time: 25:00 is shown as 25:00:00.
            if (isLong)
            {
                return 46;
            }

            if (isOver)
            {
                return 0;
            }

            return (half >= 0 ? 18 : 20) + (hasSeconds ? 1 : 0);
        }
    }

    // A date and nothing else, spaces around it aside.
    static TypedDate? Day(CharSpan text, DateReading reading)
    {
        Span<DatePart> parts = stackalloc DatePart[3];
        Span<char> marks = stackalloc char[3];
        var rest = text.Trim(' ');
        var count = 0;
        while (rest.Length > 0)
        {
            if (count == 3 ||
                Part(ref rest) is not { } part)
            {
                return null;
            }

            parts[count] = part;
            count++;
            if (rest.Length > 0)
            {
                marks[count - 1] = Mark(ref rest);
                if (rest.Length == 0)
                {
                    return null;
                }
            }
        }

        var (first, second, third) = (parts[0], parts[1], parts[2]);
        var isJoined = !marks.Contains(',');
        if (count == 2)
        {
            if (!isJoined ||
                (first.IsName && second.IsName))
            {
                return null;
            }

            if (second.IsName)
            {
                return Of(reading.Year, second, first, 16);
            }

            if (!first.IsName &&
                marks[0] != '/')
            {
                return null;
            }

            return Of(reading.Year, first, second, 16) ??
                   Of(second.Year, first, new(1, 1), 17);
        }

        if (count < 3 ||
            third.IsName)
        {
            return null;
        }

        if (second.IsName)
        {
            return isJoined && !first.IsName ? Of(third.Year, second, first, 15) : null;
        }

        if (first.IsName)
        {
            return marks[1] == ',' ? Of(third.Year, first, second, 15) : null;
        }

        if (marks[0] != '/' ||
            marks[1] != '/')
        {
            return null;
        }

        return first.Digits == 4 ? Of(first.Year, second, third, 14) : Of(third.Year, first, second, 14);

        TypedDate? Of(int? year, DatePart month, DatePart day, int format)
        {
            if (year is not { } known ||
                month.Digits > 2 ||
                month.Number is < 1 or > 12 ||
                day.Digits > 2 ||
                day.Number < 1)
            {
                return null;
            }

            // The 29 February 1900 Excel counts, which no DateTime is, is the day after the 28th.
            if (reading.System == DateSystem.From1900 &&
                known == 1900 &&
                month.Number == 2 &&
                day.Number == 29)
            {
                return new(60, format);
            }

            if (day.Number > DateTime.DaysInMonth(known, month.Number))
            {
                return null;
            }

            var serial = ExcelSerials.ToSerial(new(known, month.Number, day.Number), reading.System);
            if (serial < ExcelSerials.MinSerial(reading.System))
            {
                return null;
            }

            return new(serial, format);
        }
    }

    // Takes a number or a month's name off the front.
    static DatePart? Part(ref CharSpan rest)
    {
        var length = 0;
        if (char.IsAsciiDigit(rest[0]))
        {
            while (length < rest.Length &&
                   char.IsAsciiDigit(rest[length]))
            {
                length++;
            }

            if (length > 4)
            {
                return null;
            }

            var number = int.Parse(rest[..length], CultureInfo.InvariantCulture);
            rest = rest[length..];
            return new(number, length);
        }

        while (length < rest.Length &&
               char.IsAsciiLetter(rest[length]))
        {
            length++;
        }

        if (length < 3)
        {
            return null;
        }

        for (var index = 0; index < months.Length; index++)
        {
            if (months[index].AsSpan().StartsWith(rest[..length], StringComparison.OrdinalIgnoreCase))
            {
                rest = rest[length..];
                return new(index + 1, 0);
            }
        }

        return null;
    }

    // Takes what is between two parts off the front, spaces around it included: '/' for a slash or a dash, ',' for a
    // comma with a space after it, and ' ' where there are only spaces, or nothing.
    static char Mark(ref CharSpan rest)
    {
        rest = rest.TrimStart(' ');
        if (rest.Length == 0)
        {
            return ' ';
        }

        if (rest[0] is '/' or '-')
        {
            rest = rest[1..].TrimStart(' ');
            return '/';
        }

        if (rest.StartsWith(", "))
        {
            rest = rest[2..].TrimStart(' ');
            return ',';
        }

        return ' ';
    }

    // A number as it is written, or a month's name, which has no digits.
    readonly record struct DatePart(int Number, int Digits)
    {
        public bool IsName => Digits == 0;

        public int? Year =>
            Digits switch
            {
                1 or 2 => Number < 30 ? 2000 + Number : 1900 + Number,
                4 when Number >= 1900 => Number,
                _ => null
            };
    }
}
