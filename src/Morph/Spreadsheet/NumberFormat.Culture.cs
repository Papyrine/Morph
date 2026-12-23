/// <summary>
/// What a format code leaves to a language or a region.
///
/// Built-in format 14 is Excel's system short date: it is stored as <c>m/d/yyyy</c> (and a chart caches
/// it so), but Office shows it in the order the machine's region gives its dates — PowerPoint on an
/// en-AU machine draws a 1 May 2002 category as <c>1/05/2002</c> (chart-area). The long date and time
/// of the Format Cells list are the region's too, marked by the group the code opens with
/// (<c>[$-F800]</c>, <c>[$-F400]</c>). Every other code is fixed, and with the invariant culture these
/// are too, so output stays the same on every machine unless a culture is asked for.
/// </summary>
static partial class NumberFormat
{
    const string systemShortDate = "m/d/yyyy";

    /// <summary>
    /// The code to format with under <paramref name="culture"/>: the culture's own pattern in place of
    /// the system short date, long date or time, and any other code as it is.
    /// </summary>
    [return: NotNullIfNotNull(nameof(code))]
    public static string? Localize(string? code, CultureInfo culture)
    {
        if (code == null ||
            Equals(culture, CultureInfo.InvariantCulture))
        {
            return code;
        }

        if (string.Equals(code, systemShortDate, StringComparison.OrdinalIgnoreCase))
        {
            return PatternCode(culture.DateTimeFormat.ShortDatePattern, culture.DateTimeFormat);
        }

        if (!code.StartsWith("[$-", StringComparison.Ordinal) ||
            code.IndexOf(']') is var close && close < 0)
        {
            return code;
        }

        var pattern = code[3..close].ToUpperInvariant() switch
        {
            "F800" or "X-SYSDATE" => culture.DateTimeFormat.LongDatePattern,
            "F400" or "X-SYSTIME" => culture.DateTimeFormat.LongTimePattern,
            _ => null
        };
        if (pattern == null)
        {
            return code;
        }

        // The culture's language with its pattern, for the names of its days and months
        return $"[$-{culture.Name}]{PatternCode(pattern, culture.DateTimeFormat)}";
    }

    // A .NET date or time pattern as an Excel format code: the day, month, year, hour, minute and
    // second runs carry over (a month's M becoming m, an hour's H h), '/' and ':' become the culture's
    // own separators, tt AM/PM, and anything else — quoted text, other letters — is kept as quoted
    // literal text.
    static string PatternCode(string pattern, DateTimeFormatInfo format)
    {
        var code = new StringBuilder();
        for (var index = 0; index < pattern.Length; index++)
        {
            var character = pattern[index];
            switch (character)
            {
                case 'd' or 'M' or 'y' or 'h' or 'H' or 'm' or 's':
                    var run = 1;
                    while (index + run < pattern.Length && pattern[index + run] == character)
                    {
                        run++;
                    }

                    code.Append(char.ToLowerInvariant(character), run);
                    index += run - 1;
                    break;

                case 't':
                    code.Append("AM/PM");
                    while (index + 1 < pattern.Length && pattern[index + 1] == 't')
                    {
                        index++;
                    }

                    break;

                case '/':
                    AppendLiteral(code, format.DateSeparator);
                    break;

                case ':':
                    AppendLiteral(code, format.TimeSeparator);
                    break;

                case '\'' or '"':
                    var end = pattern.IndexOf(character, index + 1);
                    if (end < 0)
                    {
                        end = pattern.Length;
                    }

                    AppendLiteral(code, pattern[(index + 1)..end]);
                    index = end;
                    break;

                case '\\' when index + 1 < pattern.Length:
                    AppendLiteral(code, pattern[++index].ToString());
                    break;

                default:
                    AppendLiteral(code, character.ToString());
                    break;
            }
        }

        return code.ToString();
    }

    // Text a date code shows as it is: the separators Excel's date codes write bare stay bare, and
    // anything else is quoted, so a letter in it is never read as a token.
    static void AppendLiteral(StringBuilder code, string text)
    {
        if (text.All(_ => _ is '-' or '/' or ' ' or ',' or '.' or ':'))
        {
            code.Append(text);
            return;
        }

        code.Append('"').Append(text.Replace("\"", "")).Append('"');
    }

    /// <summary>
    /// A <c>[$symbol-locale]</c> group: a currency symbol, which prints, and the language the code's
    /// days and months are named in, as a hexadecimal id (<c>409</c>) or a tag (<c>en-US</c>). Either
    /// may be missing: <c>[$€-2]</c>, <c>[$-409]</c>. A bracket of any other kind prints nothing.
    /// </summary>
    readonly record struct LocaleGroup(string Symbol, string Locale)
    {
        public static LocaleGroup Read(CharSpan inner)
        {
            if (inner is not ['$', ..])
            {
                return new(string.Empty, string.Empty);
            }

            var group = inner[1..];
            var dash = group.IndexOf('-');
            if (dash < 0)
            {
                return new(group.ToString(), string.Empty);
            }

            return new(group[..dash].ToString(), group[(dash + 1)..].ToString());
        }

        /// <summary>The names the group's language has for days and months, English where it names none.</summary>
        public DateNames Names()
        {
            if (Locale.Length == 0)
            {
                return DateNames.English;
            }

            try
            {
                if (!uint.TryParse(Locale, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var id))
                {
                    if (Locale.StartsWith("en", StringComparison.OrdinalIgnoreCase) ||
                        Locale.StartsWith("x-", StringComparison.OrdinalIgnoreCase))
                    {
                        return DateNames.English;
                    }

                    return DateNames.Of(CultureInfo.GetCultureInfo(Locale));
                }

                // The low word is the language; what stands above it is the calendar and the digits. A
                // primary language of none or English is English, and so are the system's own F800 and
                // F400, and what names no country: [$-1] shows January, though 1 is Arabic
                var language = (int) (id & 0xFFFF);
                if (language < 0x400 ||
                    (language & 0x3FF) is 0 or 0x09)
                {
                    return DateNames.English;
                }

                return DateNames.Of(CultureInfo.GetCultureInfo(language));
            }
            catch (CultureNotFoundException)
            {
                // A language this machine does not have, as a browser's trimmed set may not
                return DateNames.English;
            }
        }
    }

    /// <summary>The names of a language's months, January first, and days, Sunday first.</summary>
    sealed record DateNames(string[] ShortMonths, string[] LongMonths, string[] ShortDays, string[] LongDays)
    {
        public static DateNames English { get; } = new(
            ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
            [
                "January", "February", "March", "April", "May", "June",
                "July", "August", "September", "October", "November", "December"
            ],
            ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
            ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]);

        // Excel names the month in the nominative beside a day as well: 31 styczeń, not stycznia
        public static DateNames Of(CultureInfo culture)
        {
            var format = culture.DateTimeFormat;
            return new(format.AbbreviatedMonthNames, format.MonthNames, format.AbbreviatedDayNames, format.DayNames);
        }
    }
}
