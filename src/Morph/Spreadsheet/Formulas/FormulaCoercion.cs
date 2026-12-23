/// <summary>
/// How Excel turns one kind of value into another: text into a number for arithmetic, a number into
/// text for <c>&amp;</c>, anything into a logical for IF; and how it orders values of different kinds
/// (numbers before text before logicals, text without regard to case).
/// </summary>
static class FormulaCoercion
{
    [DateTimeFormat]
    static readonly string[] dateFormats =
    [
        "yyyy-MM-dd",
        "yyyy-MM-ddTHH:mm:ss",
        "yyyy-MM-dd HH:mm:ss",
        "yyyy-MM-dd HH:mm",
        "yyyy/MM/dd",
        "M/d/yyyy",
        "M/d/yy",
        "M/d/yyyy H:mm",
        "M/d/yyyy H:mm:ss",
        "M/d/yyyy h:mm tt",
        "d-MMM-yyyy",
        "d-MMM-yy",
        "d MMM yyyy",
        "MMM d, yyyy",
        "MMMM d, yyyy",
        "d MMMM yyyy",
        "MMM-yy",
        "MMMM yyyy"
    ];

    [DateTimeFormat]
    static readonly string[] timeFormats =
    [
        "H:mm",
        "H:mm:ss",
        "h:mm tt",
        "h:mm:ss tt",
        "h tt"
    ];

    /// <summary>The serial day Excel keeps a date as, in the workbook's date system (<see cref="ExcelSerials.ToSerial"/>).</summary>
    public static double ToSerial(DateTime date, DateSystem dateSystem) =>
        ExcelSerials.ToSerial(date, dateSystem);

    /// <summary>A serial as a moment (<see cref="ExcelSerials.ToDateTime"/>).</summary>
    public static DateTime FromSerial(double serial, DateSystem dateSystem) =>
        ExcelSerials.ToDateTime(serial, dateSystem);

    /// <summary>
    /// A value as a number, for arithmetic: blank is 0, a logical 1 or 0, text read if it can be, a
    /// date in text as its serial in <paramref name="dateSystem"/>.
    /// </summary>
    public static FormulaValue ToNumber(FormulaValue value, DateSystem dateSystem)
    {
        switch (value.Kind)
        {
            case FormulaValueKind.Number:
            case FormulaValueKind.Error:
                return value;
            case FormulaValueKind.Blank:
                return FormulaValue.FromNumber(0);
            case FormulaValueKind.Boolean:
                return FormulaValue.FromNumber(value.Number);
            case FormulaValueKind.Text:
                if (ParseNumber(value.Text, dateSystem) is { } number)
                {
                    return FormulaValue.FromNumber(number);
                }

                return FormulaValue.FromError(FormulaError.Value);
            default:
                return FormulaValue.FromError(FormulaError.Value);
        }
    }

    /// <summary>
    /// Text read as a number the way Excel reads it typed into a cell: <c>1,234.5</c>, <c>50%</c>,
    /// <c>$12</c>, <c>(5)</c>, <c>1E3</c>, a date or a time. Null when it is not one.
    /// </summary>
    public static double? ParseNumber(CharSpan text, DateSystem dateSystem)
    {
        var trimmed = text.Trim();
        if (trimmed.Length == 0)
        {
            return null;
        }

        var negative = false;
        if (trimmed.Length > 2 &&
            trimmed[0] == '(' &&
            trimmed[^1] == ')')
        {
            negative = true;
            trimmed = trimmed[1..^1].Trim();
        }

        var scale = 1d;
        if (trimmed.EndsWith('%'))
        {
            scale = 0.01;
            trimmed = trimmed[..^1].TrimEnd();
        }

        var unsigned = trimmed;
        var sign = 1d;
        if (unsigned.StartsWith('-') ||
            unsigned.StartsWith('+'))
        {
            sign = unsigned[0] == '-' ? -1 : 1;
            unsigned = unsigned[1..].TrimStart();
        }

        if (unsigned.StartsWith('$'))
        {
            unsigned = unsigned[1..].TrimStart();
        }

        if (unsigned.Length > 0 &&
            (char.IsAsciiDigit(unsigned[0]) || unsigned[0] == '.') &&
            double.TryParse(unsigned, NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out var number) &&
            ThousandsInPlace(unsigned))
        {
            var result = sign * number * scale;
            if (negative)
            {
                result = -result;
            }

            return result;
        }

        if (scale != 1 ||
            negative)
        {
            return null;
        }

        return ParseDate(trimmed, dateSystem);
    }

    // "1,234" is a thousand and more; "1,2" is not a number at all.
    static bool ThousandsInPlace(CharSpan text)
    {
        var point = text.IndexOfAny('.', 'e', 'E');
        var whole = point < 0 ? text : text[..point];
        var comma = whole.IndexOf(',');
        if (comma < 0)
        {
            return true;
        }

        // Every group after the first is three digits.
        var rest = whole[(comma + 1)..];
        foreach (var range in rest.Split(','))
        {
            if (rest[range].Length != 3)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>A date or a time typed as text, as its serial; null when it is neither.</summary>
    public static double? ParseDate(CharSpan text, DateSystem dateSystem)
    {
        var trimmed = text.Trim();
        if (trimmed.Length < 3 ||
            !trimmed.ContainsAnyInRange('0', '9'))
        {
            return null;
        }

        if (DateTime.TryParseExact(trimmed, timeFormats, CultureInfo.InvariantCulture, DateTimeStyles.NoCurrentDateDefault | DateTimeStyles.AllowWhiteSpaces, out var time) &&
            time.Date == DateTime.MinValue.Date)
        {
            return time.TimeOfDay.TotalDays;
        }

        return ParseDay(trimmed, dateSystem);
    }

    /// <summary>
    /// A date typed as text, as its serial; null when it is not a date, a time on its own included.
    /// DATEVALUE reads only this, since a time alone has no day and its serial is below the 1904
    /// system's first day as well as the 1900 system's.
    /// </summary>
    public static double? ParseDay(CharSpan text, DateSystem dateSystem)
    {
        if (DateTime.TryParseExact(text.Trim(), dateFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out var date))
        {
            return ToSerial(date, dateSystem);
        }

        return null;
    }

    /// <summary>A value as text, for <c>&amp;</c> and the text functions.</summary>
    public static FormulaValue ToText(FormulaValue value) =>
        value.Kind switch
        {
            FormulaValueKind.Text or FormulaValueKind.Error => value,
            FormulaValueKind.Blank => FormulaValue.EmptyText,
            FormulaValueKind.Boolean when value.Boolean => FormulaValue.FromText("TRUE"),
            FormulaValueKind.Boolean => FormulaValue.FromText("FALSE"),
            FormulaValueKind.Number => FormulaValue.FromText(NumberText(value.Number)),
            _ => FormulaValue.FromError(FormulaError.Value)
        };

    /// <summary>
    /// A number as Excel writes it into text: to fifteen significant digits, without a thousands
    /// separator, in E notation only where it would take more than twenty characters written out.
    /// </summary>
    public static string NumberText(double number) =>
        NumberText(number, 20);

    /// <summary>
    /// A number as Excel's formula bar shows it, which goes one character further than text does
    /// before E notation: 1E+20 there is 100000000000000000000.
    /// </summary>
    public static string NumberInputText(double number) =>
        NumberText(number, 21);

    static string NumberText(double number, int longest)
    {
        // A whole number of up to fifteen digits, as most are.
        if (Math.Abs(number) < 1e15 &&
            number == Math.Truncate(number))
        {
            return ((long) number).ToString(CultureInfo.InvariantCulture);
        }

        // The digits and the power of ten apart: "-1.23456789012345E-005".
        var scientific = number.ToString("E14", CultureInfo.InvariantCulture);
        var mark = scientific.IndexOf('E');
        var power = int.Parse(scientific.AsSpan(mark + 1), CultureInfo.InvariantCulture);
        var sign = number < 0 ? "-" : string.Empty;
        var digits = scientific[sign.Length..mark].Replace(".", string.Empty, StringComparison.Ordinal).TrimEnd('0');
        string plain;
        int length;
        if (power < 0)
        {
            length = 1 - power + digits.Length;
            plain = length > longest ? string.Empty : $"0.{new string('0', -power - 1)}{digits}";
        }
        else if (digits.Length <= power + 1)
        {
            length = power + 1;
            plain = length > longest ? string.Empty : digits.PadRight(length, '0');
        }
        else
        {
            length = digits.Length + 1;
            plain = $"{digits[..(power + 1)]}.{digits[(power + 1)..]}";
        }

        if (length <= longest)
        {
            return sign + plain;
        }

        var fraction = digits.Length > 1 ? $".{digits[1..]}" : string.Empty;
        return $"{sign}{digits[0]}{fraction}E{power.ToString("+00;-00", CultureInfo.InvariantCulture)}";
    }

    /// <summary>
    /// The number a number reads as to fifteen significant digits, which is what Excel shows, rounds and
    /// compares: 435 for the 434.99999999999994 that 4.35*100 comes to.
    /// </summary>
    public static double ToFifteenDigits(double number)
    {
        if (Math.Abs(number) < 1e15 &&
            number == Math.Truncate(number))
        {
            return number;
        }

        Span<char> digits = stackalloc char[32];
        if (number.TryFormat(digits, out var written, "G15", CultureInfo.InvariantCulture) &&
            double.TryParse(digits[..written], NumberStyles.Float, CultureInfo.InvariantCulture, out var rounded))
        {
            return rounded;
        }

        return number;
    }

    /// <summary>A value as a logical, for IF, AND and the like: text other than TRUE and FALSE is #VALUE!.</summary>
    public static FormulaValue ToBoolean(FormulaValue value)
    {
        switch (value.Kind)
        {
            case FormulaValueKind.Boolean:
            case FormulaValueKind.Error:
                return value;
            case FormulaValueKind.Blank:
                return FormulaValue.False;
            case FormulaValueKind.Number:
                return FormulaValue.FromBoolean(value.Number != 0);
            case FormulaValueKind.Text:
                if (value.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
                {
                    return FormulaValue.True;
                }

                if (value.Text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                {
                    return FormulaValue.False;
                }

                return FormulaValue.FromError(FormulaError.Value);
            default:
                return FormulaValue.FromError(FormulaError.Value);
        }
    }

    // Numbers, then text, then logicals.
    static int Rank(FormulaValue value) =>
        value.Kind switch
        {
            FormulaValueKind.Number => 0,
            FormulaValueKind.Text => 1,
            FormulaValueKind.Boolean => 2,
            _ => 3
        };

    /// <summary>
    /// Orders two values as Excel's comparison operators do. A blank takes the other's kind — 0, "" or
    /// FALSE — and two numbers that read the same to fifteen significant digits are equal, which is why
    /// <c>=0.1+0.2=0.3</c> is TRUE.
    /// </summary>
    public static int Compare(FormulaValue left, FormulaValue right)
    {
        left = Fill(left, right);
        right = Fill(right, left);
        if (left.IsBlank &&
            right.IsBlank)
        {
            return 0;
        }

        var leftRank = Rank(left);
        var rightRank = Rank(right);
        if (leftRank != rightRank)
        {
            return leftRank.CompareTo(rightRank);
        }

        switch (left.Kind)
        {
            case FormulaValueKind.Number:
                return CompareNumbers(left.Number, right.Number);
            case FormulaValueKind.Text:
                return Math.Sign(string.Compare(left.Text, right.Text, CultureInfo.InvariantCulture, CompareOptions.IgnoreCase));
            default:
                return left.Number.CompareTo(right.Number);
        }
    }

    /// <summary>
    /// Orders two numbers as <c>=</c>, <c>&lt;</c> and a criterion do, by what they read as to fifteen
    /// digits: 1+22*2^-52 is 1 and 1+23*2^-52, which reads 1.00000000000001, is not. A lookup and RANK
    /// compare the numbers themselves.
    /// </summary>
    public static int CompareNumbers(double left, double right)
    {
        // Only numbers this near can read the same, so most are never written out.
        if (left == right ||
            (Math.Abs(left - right) <= Math.Max(Math.Abs(left), Math.Abs(right)) * 1e-14 &&
             ToFifteenDigits(left) == ToFifteenDigits(right)))
        {
            return 0;
        }

        return left.CompareTo(right);
    }

    static FormulaValue Fill(FormulaValue value, FormulaValue other)
    {
        if (!value.IsBlank)
        {
            return value;
        }

        return other.Kind switch
        {
            FormulaValueKind.Number => FormulaValue.FromNumber(0),
            FormulaValueKind.Text => FormulaValue.EmptyText,
            FormulaValueKind.Boolean => FormulaValue.False,
            _ => value
        };
    }
}
