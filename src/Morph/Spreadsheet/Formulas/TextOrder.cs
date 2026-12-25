/// <summary>
/// The order Excel puts texts in, for <c>&lt;</c>, SORT, a lookup and a criterion: without regard to case, spaces and
/// marks before digits and digits before letters, an accent and then a hyphen or an apostrophe deciding only between
/// texts that are otherwise the same. "coop" is before "co-op", and both are before "cop".
/// </summary>
/// <remarks>
/// The order of the marks is that of Excel's SORT, asked over COM of every character a western font has. It is not the
/// one .NET compares by, which has an underscore first of all and a hyphen count as much as a letter.
/// </remarks>
static class TextOrder
{
    // What stands before the digits, in order.
    const string marks =
        " \u3000\u00A0\t\n\r\u2002\u2009\u200B!\"#$%&()*,.\u2024/:;?@[\\]^\u02C6_`{|}~\u00A1\u00A6\u00A8\u00AF\u00B4\u00B8\u00BF\u02C7\u02D8\u02DA\u02DC" +
        "\u2016\u2017\u2018\u2019\u201A\u201B\u201C\u201D\u201E\u201F\u2032\u2033\u2039\u203A\u00A2\u00A3\u00A4\u00A5\u20AC+\u2044<=\u2260>\u00B1\u00AB\u00BB\u00D7\u00F7" +
        "\u2202\u2211\u221A\u2248\u2264\u2265\u25A0\u25CF\u2192\u2190\u00A7\u00A9\u00AC\u00AE\u00B0\u00B5\u00B6\u00B7\u2025\u2026\u2605\u2713\u2020\u2021\u2022\u2023\u2030";

    // What counts only between texts that are the same without it, in order.
    const string light = "\u007F'-\u2212\u2010\u2011\u2027\u2012\u2013\u2014\u2015";

    // The kinds of character, in order, and room in each for its own.
    const int symbols = 1 << 17;
    const int digits = 2 << 17;
    const int letters = 3 << 17;
    const int others = 4 << 17;

    static readonly int[] ascii = [.. Enumerable.Range(0, 128).Select(_ => Weigh((char) _))];

    // What a character comes in order by, 0 for one that is passed over.
    static int Weigh(char value)
    {
        var mark = marks.IndexOf(value);
        if (mark >= 0)
        {
            return mark + 1;
        }

        if (char.IsAsciiDigit(value))
        {
            return digits + value;
        }

        if (char.IsAsciiLetter(value))
        {
            return letters + char.ToLowerInvariant(value);
        }

        if (value < 128 ||
            light.Contains(value) ||
            char.GetUnicodeCategory(value) is UnicodeCategory.Format or UnicodeCategory.NonSpacingMark)
        {
            return 0;
        }

        return char.IsLetterOrDigit(value) || char.IsSurrogate(value) ? others + value : symbols + value;
    }

    static int Weight(char value) => value < 128 ? ascii[value] : Weigh(value);

    /// <summary>Orders two texts: less than 0 where the first is before the second, and 0 where they are the same but for case.</summary>
    public static int Compare(string left, string right)
    {
        var order = Characters(left, right, out var plain);
        if (order != 0)
        {
            return order;
        }

        // Letters and digits alone, the same throughout.
        if (plain)
        {
            return 0;
        }

        var exact = Math.Sign(string.Compare(left, right, CultureInfo.InvariantCulture, CompareOptions.IgnoreCase));
        if (exact == 0)
        {
            return 0;
        }

        order = Math.Sign(string.Compare(Weighty(left), Weighty(right), CultureInfo.InvariantCulture, CompareOptions.IgnoreCase));
        if (order == 0)
        {
            order = Lights(left, right);
        }

        return order == 0 ? exact : order;
    }

    // The order of two texts by the characters that count, accents aside. `plain` is whether nothing else is in them.
    static int Characters(string left, string right, out bool plain)
    {
        plain = true;
        var i = 0;
        var j = 0;
        var restOfLeft = '\0';
        var restOfRight = '\0';
        while (true)
        {
            var first = Next(left, ref i, ref restOfLeft, ref plain);
            var second = Next(right, ref j, ref restOfRight, ref plain);
            if (first != second)
            {
                var order = first > others && second > letters || second > others && first > letters
                    ? Letters((char) (first & 0x1FFFF), (char) (second & 0x1FFFF))
                    : first.CompareTo(second);
                if (order != 0)
                {
                    return order;
                }
            }
            else if (first == 0)
            {
                return 0;
            }
        }
    }

    // The next character that counts, by its weight; 0 at the end.
    static int Next(string text, ref int index, ref char rest, ref bool plain)
    {
        if (rest != '\0')
        {
            var second = rest;
            rest = '\0';
            return letters + second;
        }

        while (index < text.Length)
        {
            var value = text[index++];
            if (value > 127)
            {
                plain = false;
                if (Two(value) is { } two)
                {
                    rest = two[1];
                    return letters + two[0];
                }
            }

            var weight = Weight(value);
            if (weight != 0)
            {
                return weight;
            }

            plain = false;
        }

        return 0;
    }

    // A character that stands for two letters.
    static string? Two(char value) =>
        value switch
        {
            '\u00DF' => "ss",
            '\u00C6' or '\u00E6' => "ae",
            '\u0152' or '\u0153' => "oe",
            '\u0132' or '\u0133' => "ij",
            '\u00DE' or '\u00FE' => "th",
            '\u2122' => "tm",
            '\u2116' => "no",
            _ => null
        };

    // Two letters where one is not of the plain alphabet, accents aside.
    static int Letters(char left, char right) =>
        Math.Sign(CultureInfo.InvariantCulture.CompareInfo.Compare([left], [right], CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace));

    // A text without what counts only between texts that are the same.
    static string Weighty(string text) =>
        string.Concat(text.Where(_ => !light.Contains(_)));

    // Between two texts that differ in a hyphen or an apostrophe alone: the one that has it nearer the start is after
    // the other ("coop-" is before "co-op"), as is the one with more of them.
    static int Lights(string left, string right)
    {
        var i = 0;
        var j = 0;
        var before = 0;
        var other = 0;
        while (true)
        {
            var first = NextLight(left, ref i, ref before);
            var second = NextLight(right, ref j, ref other);
            if (first < 0 ||
                second < 0)
            {
                return Math.Sign(first.CompareTo(second));
            }

            if (before != other)
            {
                return before < other ? 1 : -1;
            }

            if (first != second)
            {
                return first < second ? -1 : 1;
            }
        }
    }

    // The next hyphen or the like, by its place in the order of them, and how much there is before it; -1 at the end.
    static int NextLight(string text, ref int index, ref int before)
    {
        while (index < text.Length)
        {
            var place = light.IndexOf(text[index++]);
            if (place >= 0)
            {
                return place;
            }

            before++;
        }

        return -1;
    }
}
