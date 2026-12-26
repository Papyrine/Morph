/// <summary>
/// How Excel turns one kind of value into another: text into a number for arithmetic, a number into
/// text for <c>&amp;</c>, anything into a logical for IF; and how it orders values of different kinds
/// (numbers before text before logicals, text without regard to case).
/// </summary>
static class FormulaCoercion
{
    // The largest number that can be typed; what comes to more is text.
    const double largest = 9.99999999999999E+307;

    // Below the smallest number a double holds in full, 2.2250738585072014E-308, is 0.
    const double smallest = 2.2250738585072014E-308;

    /// <summary>The most characters a text has.</summary>
    public const int LongestText = 32_767;

    /// <summary>
    /// Two texts put together as &amp; and CONCATENATE do it, which leave out what there is past the most characters a
    /// text has. What a formula doubles in every row of a column comes to no more than that either.
    /// </summary>
    public static string Join(string left, string right)
    {
        if (left.Length + right.Length <= LongestText)
        {
            return left + right;
        }

        return string.Concat(left, right.AsSpan(0, LongestText - left.Length));
    }

    /// <summary>The serial day Excel keeps a date as, in the workbook's date system (<see cref="ExcelSerials.ToSerial"/>).</summary>
    public static double ToSerial(DateTime date, DateSystem dateSystem) =>
        ExcelSerials.ToSerial(date, dateSystem);

    /// <summary>A serial as a moment (<see cref="ExcelSerials.ToDateTime"/>).</summary>
    public static DateTime FromSerial(double serial, DateSystem dateSystem) =>
        ExcelSerials.ToDateTime(serial, dateSystem);

    /// <summary>
    /// A value as a number, for arithmetic: blank is 0, a logical 1 or 0, text read if it can be, a
    /// date in text as its serial by <paramref name="reading"/>.
    /// </summary>
    public static FormulaValue ToNumber(FormulaValue value, DateReading reading)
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
                if (ParseNumber(value.Text, reading) is { } number)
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
    /// <c>$12</c>, <c>(5)</c>, <c>1E3</c>, <c>1 1/2</c>, a date or a time. Null when it is not one. What goes with a
    /// number is there once at the most and in any order, <c>$-5</c> and <c>%5</c> too, but that one in brackets has no
    /// sign, one of dollars is no percentage, and only spaces stand beside them: a tab or a space that does not break
    /// makes it text.
    /// </summary>
    public static double? ParseNumber(CharSpan text, DateReading reading)
    {
        var trimmed = text.Trim(' ');
        if (trimmed.Length == 0 ||
            char.IsWhiteSpace(trimmed[0]) ||
            char.IsWhiteSpace(trimmed[^1]))
        {
            return null;
        }

        return ParseAmount(trimmed) ?? DateText.Read(trimmed, reading)?.Serial;
    }

    /// <summary>
    /// <see cref="ParseNumber"/> of what is a number as it stands, and no date or time: <c>$1,234.50</c>, <c>50%</c>,
    /// <c>1E3</c>, <c>1 1/2</c>; and <c>1/2</c> too where <paramref name="amongNumbers"/>, which is a day anywhere else.
    /// </summary>
    public static double? ParseAmount(CharSpan text, bool amongNumbers = false)
    {
        var unsigned = text.Trim(' ');
        var sign = 0d;
        var hasDollar = false;
        var isHundredths = false;
        var isBracketed = false;
        while (unsigned.Length > 0)
        {
            var ch = unsigned[0];
            if (ch is '-' or '+' &&
                sign == 0 &&
                !isBracketed)
            {
                sign = ch == '-' ? -1 : 1;
            }
            else if (ch == '$' &&
                     !hasDollar)
            {
                hasDollar = true;
            }
            else if (ch == '%' &&
                     !isHundredths)
            {
                isHundredths = true;
            }
            else if (ch == '(' &&
                     sign == 0 &&
                     !isBracketed)
            {
                isBracketed = true;
            }
            else
            {
                break;
            }

            unsigned = unsigned[1..].TrimStart(' ');
        }

        var isOpen = isBracketed;
        while (unsigned.Length > 0)
        {
            var ch = unsigned[^1];
            if (ch == '%' &&
                !isHundredths)
            {
                isHundredths = true;
            }
            else if (ch == ')' &&
                     isOpen)
            {
                isOpen = false;
            }
            else
            {
                break;
            }

            unsigned = unsigned[..^1].TrimEnd(' ');
        }

        if (isOpen ||
            (hasDollar && isHundredths))
        {
            return null;
        }

        var fraction = 0d;
        if (unsigned.Contains('/'))
        {
            if (TakeFraction(ref unsigned, amongNumbers) is not { } taken)
            {
                return null;
            }

            fraction = taken;
        }

        if (unsigned.Length > 0 &&
            (char.IsAsciiDigit(unsigned[0]) || unsigned[0] == '.') &&
            double.TryParse(FormulaLexer.Cut(unsigned), NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out var number) &&
            ThousandsInPlace(unsigned))
        {
            var result = (sign < 0 || isBracketed ? -1 : 1) * (number + fraction) * (isHundredths ? 0.01 : 1);

            // Too large for a cell, or too small to be told from 0, it is text: 1E+308, 1E-400.
            if (Math.Abs(result) > largest ||
                (number == 0 && HasDigits(unsigned)))
            {
                return null;
            }

            if (Math.Abs(result) < smallest)
            {
                return 0;
            }

            return result;
        }

        return null;
    }

    // Takes the fraction off the end of "1 1/2", which is a whole number, one space and a fraction, or of "1/2" where that
    // is one, and leaves the whole number.
    static double? TakeFraction(ref CharSpan text, bool amongNumbers)
    {
        var space = text.IndexOf(' ');
        var isAlone = space < 0;
        if (isAlone)
        {
            if (!amongNumbers)
            {
                return null;
            }
        }
        else if (text[..space].ContainsAny('.', 'e', 'E'))
        {
            return null;
        }

        // Alone, one of nothing is no fraction, and any zeros can stand before it.
        var fraction = isAlone ? text.TrimStart('0') : text[(space + 1)..];
        var slash = fraction.IndexOf('/');
        if (slash < 0 ||
            Part(fraction[..slash]) is not { } top ||
            Part(fraction[(slash + 1)..]) is not { } bottom ||
            bottom == 0)
        {
            return null;
        }

        text = isAlone ? "0" : text[..space];
        return (double) top / bottom;

        // Neither goes past 32,767.
        static int? Part(CharSpan digits)
        {
            if (digits.Length is 0 or > 5 ||
                digits.ContainsAnyExceptInRange('0', '9'))
            {
                return null;
            }

            var number = int.Parse(digits, CultureInfo.InvariantCulture);
            return number <= short.MaxValue ? number : null;
        }
    }

    // Whether a number's text has a digit other than 0 before its exponent.
    static bool HasDigits(CharSpan text)
    {
        var exponent = text.IndexOfAny('e', 'E');
        var mantissa = exponent < 0 ? text : text[..exponent];
        return mantissa.ContainsAnyInRange('1', '9');
    }

    // "1,234" is a thousand and more, and "1,2345" ten thousand and more; "1,23" and "0,123" are not numbers at all.
    static bool ThousandsInPlace(CharSpan text)
    {
        var point = text.IndexOfAny('.', 'e', 'E');
        var whole = point < 0 ? text : text[..point];
        var comma = whole.IndexOf(',');
        if (comma < 0)
        {
            return true;
        }

        if (!whole[..comma].ContainsAnyInRange('1', '9'))
        {
            return false;
        }

        // Every group after the first is three digits or more.
        var rest = whole[(comma + 1)..];
        foreach (var range in rest.Split(','))
        {
            if (rest[range].Length < 3)
            {
                return false;
            }
        }

        return true;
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
                return TextOrder.Compare(left.Text, right.Text);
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

    /// <summary>A blank as what it is taken for beside another value: 0, "" or FALSE.</summary>
    public static FormulaValue Fill(FormulaValue value, FormulaValue other)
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
