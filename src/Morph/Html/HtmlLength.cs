/// <summary>
/// Reads the lengths of CSS and of HTML's own size attributes, in points (Word-probed 2026-12-24;
/// docs/html-import.md, Lengths).
/// </summary>
static class HtmlLength
{
    /// <summary>A CSS pixel, a 96th of an inch: Word sets text of 40px at 30pt.</summary>
    public const double PixelsToPoints = 0.75;

    // The largest size Word sets text at.
    const double maxFontSizePoints = 1638;

    // Word's sizes for CSS's keywords, xx-small to xx-large, a step up from a browser's as they were in its
    // first versions; `larger` and `smaller` are a step along them.
    static readonly double[] keywordSizes = [7.5, 10, 12, 13.5, 18, 24, 36];

    /// <summary>
    /// A CSS length that is the same wherever it stands. A number alone is pixels, as Word reads it.
    /// </summary>
    public static bool TryParse(CharSpan value, out double points)
    {
        points = 0;
        return TrySplit(value, out var number, out var unit) &&
               TryConvert(number, unit, out points);
    }

    /// <summary>
    /// A CSS length, one in <c>em</c>s being of the element's own text and one in <c>rem</c>s of the page's. Word takes
    /// the <c>em</c>s of anything but a <c>font-size</c> of 12pt text whatever the element's is, and no notice of a
    /// <c>rem</c>, as no browser does.
    /// </summary>
    public static bool TryParse(CharSpan value, double fontSizePoints, out double points)
    {
        points = 0;
        if (!TrySplit(value, out var number, out var unit))
        {
            return false;
        }

        if (EmsPerUnit(unit) is { } ems)
        {
            points = number * ems * fontSizePoints;
            return true;
        }

        if (unit.Equals("rem", StringComparison.OrdinalIgnoreCase))
        {
            points = number * HtmlTextDefaults.FontSizePoints;
            return true;
        }

        return TryConvert(number, unit, out points);
    }

    /// <summary>Whether a CSS value is a length or a percentage.</summary>
    public static bool IsLength(CharSpan value) =>
        TryParse(value, HtmlTextDefaults.FontSizePoints, out _) ||
        Fraction(value) != null;

    /// <summary>
    /// The size a CSS <c>font-size</c> sets text at within text of another, in half-points as Word stores it, or
    /// null when it says none.
    /// </summary>
    public static double? FontSize(CharSpan value, double around)
    {
        value = value.Trim();
        if (KeywordSize(value, around) is { } keyword)
        {
            return keyword;
        }

        if (!TrySplit(value, out var number, out var unit) ||
            number < 0)
        {
            return null;
        }

        double points;
        if (unit is "%")
        {
            points = number / 100 * around;
        }
        else if (!TryParse(value, around, out points))
        {
            return null;
        }

        return Math.Clamp(Math.Floor(points * 2 + 0.5) / 2, 1, maxFontSizePoints);
    }

    /// <summary>
    /// The size of a <c>&lt;font&gt;</c>'s <c>size</c>, which are those of CSS's keywords: 1 is 7.5pt and 7 is 36, and
    /// one outside them the nearest.
    /// </summary>
    public static double FontElementSize(int size) =>
        keywordSizes[Math.Clamp(size, 1, keywordSizes.Length) - 1];

    /// <summary>A CSS value in percent as a fraction, null when it is no percentage.</summary>
    public static double? Fraction(CharSpan value)
    {
        if (TrySplit(value, out var number, out var unit) &&
            unit is "%")
        {
            return number / 100;
        }

        return null;
    }

    /// <summary>A CSS value that is a number and nothing else, null for any other.</summary>
    public static double? Number(CharSpan value)
    {
        if (TrySplit(value, out var number, out var unit) &&
            unit.IsEmpty)
        {
            return number;
        }

        return null;
    }

    /// <summary>
    /// The <c>width</c> attribute of a table or a cell as HTML reads one: a number, in percent where a <c>%</c>
    /// follows it and in pixels whatever else does. Word takes no notice of one with a unit after it, <c>400px</c>
    /// among them, which every browser reads.
    /// </summary>
    public static (double? Points, double? Fraction) Dimension(string? value)
    {
        var span = value.AsSpan().Trim();
        var length = 0;
        while (length < span.Length &&
               (char.IsAsciiDigit(span[length]) || span[length] == '.'))
        {
            length++;
        }

        if (!double.TryParse(span[..length], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number) ||
            !double.IsFinite(number) ||
            number <= 0)
        {
            return (null, null);
        }

        if (span[length..].TrimStart() is ['%', ..])
        {
            return (null, number / 100);
        }

        return (number * PixelsToPoints, null);
    }

    static double? KeywordSize(CharSpan value, double around)
    {
        Span<char> lower = stackalloc char[8];
        if (value.Length > lower.Length)
        {
            return null;
        }

        lower = lower[..value.ToLowerInvariant(lower)];
        switch (lower)
        {
            case "xx-small":
                return keywordSizes[0];
            case "x-small":
                return keywordSizes[1];
            case "small":
                return keywordSizes[2];
            case "medium":
                return keywordSizes[3];
            case "large":
                return keywordSizes[4];
            case "x-large":
                return keywordSizes[5];
            case "xx-large":
                return keywordSizes[6];
            case "larger":
                return keywordSizes.FirstOrDefault(_ => _ > around, around);
            case "smaller":
                return keywordSizes.LastOrDefault(_ => _ < around, around);
            default:
                return null;
        }
    }

    // How many ems a unit of the font's size is, null for one that is not.
    static double? EmsPerUnit(CharSpan unit)
    {
        if (unit.Equals("em", StringComparison.OrdinalIgnoreCase))
        {
            return 1;
        }

        if (unit.Equals("ex", StringComparison.OrdinalIgnoreCase))
        {
            return 0.5;
        }

        return null;
    }

    static bool TryConvert(double number, CharSpan unit, out double points)
    {
        points = number;
        if (unit.IsEmpty ||
            unit.Equals("px", StringComparison.OrdinalIgnoreCase))
        {
            points *= PixelsToPoints;
            return true;
        }

        if (unit.Equals("pt", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        if (unit.Equals("pc", StringComparison.OrdinalIgnoreCase))
        {
            points *= 12;
            return true;
        }

        if (unit.Equals("in", StringComparison.OrdinalIgnoreCase))
        {
            points *= 72;
            return true;
        }

        if (unit.Equals("cm", StringComparison.OrdinalIgnoreCase))
        {
            points *= 72 / 2.54;
            return true;
        }

        if (unit.Equals("mm", StringComparison.OrdinalIgnoreCase))
        {
            points *= 72 / 25.4;
            return true;
        }

        return false;
    }

    // A number and the unit written up against it.
    static bool TrySplit(CharSpan value, out double number, out CharSpan unit)
    {
        value = value.Trim();
        var length = value.Length;
        while (length > 0 &&
               (char.IsAsciiLetter(value[length - 1]) || value[length - 1] == '%'))
        {
            length--;
        }

        unit = value[length..];
        return double.TryParse(
                   value[..length],
                   NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent,
                   CultureInfo.InvariantCulture,
                   out number) &&
               double.IsFinite(number);
    }
}
