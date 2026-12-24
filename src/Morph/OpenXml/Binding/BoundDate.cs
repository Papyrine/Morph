/// <summary>
/// The date a bound date control shows: read from the XML's own spelling and written as the control's
/// <c>w:dateFormat</c> says. Every rule is Word's (Word 16, 2026-12-25).
/// </summary>
static class BoundDate
{
    // What Word reads as a date. Anything else, a time with a zone and no T, an edge space, 30 February or
    // 3/4/2026, it shows as it stands.
    [DateTimeFormat]
    static readonly string[] spellings =
    [
        "yyyy",
        "yyyy-MM",
        "yyyyMMdd",
        "yyyy-MM-dd",
        "yyyy-MM-ddTHH:mm",
        "yyyy-MM-ddTHH:mm:ss",
        "yyyy-MM-ddTHH:mm:ss.FFFFFFF",
        "yyyy-MM-ddTHH:mmK",
        "yyyy-MM-ddTHH:mm:ssK",
        "yyyy-MM-ddTHH:mm:ss.FFFFFFFK"
    ];

    static readonly DateTime earliest = new(1900, 1, 1);

    /// <summary>
    /// The date a value spells, or null when Word reads none in it. One before 1900 is the first day of
    /// 1900. A time in a zone (<c>Z</c>, <c>+02:00</c>) Word shows in the machine's own, and Morph in UTC,
    /// as Word on a machine set to that does: a page must not depend on where it is made.
    /// </summary>
    public static DateTime? Read(string value)
    {
        if (!DateTime.TryParseExact(
                value,
                spellings,
                CultureInfo.InvariantCulture,
                DateTimeStyles.AdjustToUniversal,
                out var date))
        {
            return null;
        }

        return date < earliest ? earliest : DateTime.SpecifyKind(date, DateTimeKind.Unspecified);
    }

    /// <summary>
    /// The date as a control shows it. A control with no format has its language's short date, and one with
    /// no language is written in English.
    /// </summary>
    public static string Write(DateTime date, string? picture, string? language)
    {
        // Word shows a control's seconds as 0 whatever the time
        date = new(date.Year, date.Month, date.Day, date.Hour, date.Minute, 0);
        var format = (DateTimeFormatInfo) CultureOf(language).DateTimeFormat.Clone();
        if (format.Calendar is not GregorianCalendar &&
            CultureOf(language).OptionalCalendars.OfType<GregorianCalendar>().FirstOrDefault() is { } gregorian)
        {
            format.Calendar = gregorian;
        }

        try
        {
            return date.ToString(string.IsNullOrEmpty(picture) ? "d" : Pattern(picture), format);
        }
        catch (Exception exception) when (exception is FormatException or ArgumentOutOfRangeException)
        {
            return date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>
    /// The value a date typed in a control's format is written back as, or null when what was typed is none.
    /// </summary>
    public static string? Unwrite(string text, string? picture, string? language, bool isDateOnly)
    {
        var culture = CultureOf(language);
        if (!DateTime.TryParseExact(
                text,
                string.IsNullOrEmpty(picture) ? "d" : Pattern(picture),
                culture,
                DateTimeStyles.None,
                out var date))
        {
            return null;
        }

        return date.ToString(isDateOnly ? "yyyy-MM-dd" : "yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
    }

    static CultureInfo CultureOf(string? language)
    {
        try
        {
            return CultureInfo.GetCultureInfo(string.IsNullOrEmpty(language) ? "en-US" : language);
        }
        catch (CultureNotFoundException)
        {
            return CultureInfo.InvariantCulture;
        }
    }

    // Word's date picture as .NET writes one: d, M, y, h, H, m and s in Word's lengths, am/pm for the
    // half of the day, text in single quotes, and everything else as it stands, the / and : that .NET would
    // write as the language's own separators, its other letters and its backslash included.
    [return: DateTimeFormat]
    static string Pattern(string picture)
    {
        var pattern = new StringBuilder();
        for (var i = 0; i < picture.Length;)
        {
            var letter = picture[i];
            if (letter == '\'')
            {
                var end = picture.IndexOf('\'', i + 1);
                if (end < 0)
                {
                    end = picture.Length;
                }

                AppendText(pattern, picture.AsSpan(i + 1, end - i - 1));
                i = end + 1;
                continue;
            }

            if (picture.AsSpan(i).StartsWith("am/pm", StringComparison.OrdinalIgnoreCase))
            {
                pattern.Append("tt");
                i += "am/pm".Length;
                continue;
            }

            var length = 1;
            while (i + length < picture.Length &&
                   picture[i + length] == letter)
            {
                length++;
            }

            switch (letter)
            {
                case 'd' or 'M':
                    pattern.Append(letter, Math.Min(length, 4));
                    break;
                case 'y':
                    pattern.Append('y', length > 2 ? 4 : 2);
                    break;
                case 'h' or 'H' or 'm' or 's':
                    pattern.Append(letter, Math.Min(length, 2));
                    break;
                default:
                    AppendText(pattern, picture.AsSpan(i, length));
                    break;
            }

            i += length;
        }

        // One letter alone would be one of .NET's standard formats
        return pattern.Length == 1 ? "%" + pattern : pattern.ToString();
    }

    static void AppendText(StringBuilder pattern, CharSpan text)
    {
        foreach (var letter in text)
        {
            pattern.Append('\\').Append(letter);
        }
    }
}
