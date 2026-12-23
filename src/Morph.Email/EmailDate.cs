namespace Morph;

/// <summary>
/// Reads a message's <c>Date</c> header: RFC 5322 section 3.3, with what section 4.3 asks a reader to take
/// from older mailers, and an offset written after <c>GMT</c> or <c>UTC</c>, which neither allows and some
/// write. Any other date that says its year in full is read as .NET reads it.
///
/// MsgReader parses the header too, but turns the time to UTC, so the sender's offset is lost, and gives the
/// present for a date it cannot read.
/// </summary>
static partial class EmailDate
{
    const string months = "janfebmaraprmayjunjulaugsepoctnovdec";

    /// <summary>
    /// The date in the sender's own time. Null for one that is missing or cannot be read: it is when the
    /// message was finished (section 3.6.1), which nothing else in it says.
    /// </summary>
    public static DateTimeOffset? Read(string? header)
    {
        if (string.IsNullOrWhiteSpace(header))
        {
            return null;
        }

        var text = WithoutComments(header);
        var match = MailDate().Match(text);
        if (match.Success)
        {
            return ReadMailDate(match);
        }

        // Without the year a time alone would be of today, and a day and a month of this year.
        if (DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var date) &&
            text.Contains(date.Year.ToString("0000", CultureInfo.InvariantCulture)))
        {
            return date;
        }

        return null;
    }

    static DateTimeOffset? ReadMailDate(Match match)
    {
        var month = months.IndexOf(match.Groups["month"].Value, StringComparison.OrdinalIgnoreCase);
        if (month < 0 || month % 3 != 0)
        {
            return null;
        }

        var year = Number(match.Groups["year"]);
        year += match.Groups["year"].Length switch
        {
            2 when year < 50 => 2000,
            2 or 3 => 1900,
            _ => 0
        };

        // A leap second is written 60, which a DateTime has no place for.
        var second = Math.Min(Number(match.Groups["second"]), 59);
        var calendar = $"{year:0000}-{month / 3 + 1:00}-{Number(match.Groups["day"]):00} {Number(match.Groups["hour"]):00}:{Number(match.Groups["minute"]):00}:{second:00}";
        if (!DateTime.TryParseExact(calendar, "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out var local) ||
            // The RFC's years start at 1900, and an offset can carry the last one past what .NET counts to.
            local.Year is < 1900 or > 9998)
        {
            return null;
        }

        return new(local, Offset(match));
    }

    // A zone of any other name, or none, is read as "-0000", as section 4.3 has it: the time is UTC, and
    // nothing says where the sender was. Never as the zone of the machine that reads it.
    static TimeSpan Offset(Match match)
    {
        if (match.Groups["sign"].Success)
        {
            var minutes = Number(match.Groups["minutes"]);
            var offset = new TimeSpan(Number(match.Groups["hours"]), minutes, 0);
            if (minutes > 59 || offset.TotalHours > 14)
            {
                return TimeSpan.Zero;
            }

            return match.Groups["sign"].Value == "-" ? -offset : offset;
        }

        return TimeSpan.FromHours(match.Groups["zone"].Value.ToUpperInvariant() switch
        {
            "EDT" => -4,
            "EST" or "CDT" => -5,
            "CST" or "MDT" => -6,
            "MST" or "PDT" => -7,
            "PST" => -8,
            _ => 0
        });
    }

    // 0 for a part that is not there.
    static int Number(Group group) =>
        group.Success ? int.Parse(group.ValueSpan, NumberStyles.None, CultureInfo.InvariantCulture) : 0;

    // Comments are in parentheses, which nest, and a backslash takes the character after it as it is. They
    // and any run of spaces are left as one space.
    static string WithoutComments(string text)
    {
        var builder = new StringBuilder(text.Length);
        var depth = 0;
        for (var index = 0; index < text.Length; index++)
        {
            var character = text[index];
            switch (character)
            {
                case '\\' when depth > 0:
                    index++;
                    continue;
                case '(':
                    depth++;
                    character = ' ';
                    break;
                case ')' when depth > 0:
                    depth--;
                    continue;
                default:
                    if (depth > 0)
                    {
                        continue;
                    }

                    break;
            }

            if (!char.IsWhiteSpace(character))
            {
                builder.Append(character);
            }
            else if (builder.Length > 0 && builder[^1] != ' ')
            {
                builder.Append(' ');
            }
        }

        return builder.ToString();
    }

    // The name of the day is passed over, right or wrong, and so is whatever follows the zone. A time with AM
    // or PM is no mail date.
    [GeneratedRegex(
        """
        ^(?:[a-z]+\.?\s?,?\s?)?
        (?<day>\d{1,2})[\s-]+(?<month>[a-z]{3})[a-z]*\.?[\s-]+(?<year>\d{2,4}),?\s
        (?<hour>\d{1,2})\s?:\s?(?<minute>\d{1,2})(?:\s?:\s?(?<second>[0-5]?\d|60)(?:[.,]\d+)?)?(?!\d|\s?:|\s?[ap]\.?m\b)\s?
        (?:(?:gmt|utc?)?\s?(?<sign>[+-])\s?(?<hours>\d{1,2}):?(?<minutes>\d{2})?(?!\d)|(?<zone>[a-z]+))?
        """,
        RegexOptions.IgnoreCase | RegexOptions.IgnorePatternWhitespace | RegexOptions.CultureInvariant)]
    private static partial Regex MailDate();
}
