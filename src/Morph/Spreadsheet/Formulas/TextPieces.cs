/// <summary>
/// Which texts of a column have some three characters next to one another, or some five. A pattern with wildcards
/// is then held against the few that have the rarest of those in it, and not against every one, as a column of
/// <c>COUNTIF(B$2:B$9,"*"&amp;B2&amp;"*")</c> would in each of its rows. The start and the end of a text count as
/// characters, so there are three in <c>AB*</c>. Three alone are not enough: of three digits there are a thousand,
/// and each is in more rows the more there are.
///
/// Texts are taken in upper case, as a pattern does not go by case. In a few scripts that is not all there is to
/// it, and a text with such a character is one of the <see cref="others"/>, which might always match.
/// </summary>
sealed class TextPieces
{
    // How many characters are taken in before it is given up. Each keeps its row for the three and for the five
    // that end with it, which takes 16 bytes for names much alike and 47 for letters in no order.
    const int room = 1 << 20;

    const char start = '\uFFFE';
    const char end = '\uFFFF';
    const int few = 3;
    const int more = 5;

    readonly List<int> others = [];

    // By three characters as one number, and by five made into one, which two might share: what is found is held
    // against the pattern all the same.
    RowsByKey<ulong>? rows = new();
    int length;

    /// <summary>Takes in the text of a row.</summary>
    public void Add(string text, int row)
    {
        if (rows == null)
        {
            return;
        }

        length += text.Length;
        if (length > room)
        {
            rows = null;
            return;
        }

        foreach (var ch in text)
        {
            if (!IsPlain(ch))
            {
                var place = others.BinarySearch(row);
                if (place < 0)
                {
                    others.Insert(~place, row);
                }

                return;
            }
        }

        // The last four characters, and how many there have been.
        var before = (ulong) start;
        var count = 1;
        for (var index = 0; index <= text.Length; index++)
        {
            var ch = index < text.Length ? char.ToUpperInvariant(text[index]) : end;
            count++;
            if (count >= few)
            {
                rows.Add(Few(before, ch), row);
            }

            if (count >= more)
            {
                rows.Add(More(before, ch), row);
            }

            before = before << 16 | ch;
        }
    }

    static ulong Few(ulong before, char ch) =>
        (before << 16 | ch) & 0xFFFF_FFFF_FFFF;

    static ulong More(ulong before, char ch) =>
        (before * 0x9E37_79B9_7F4A_7C15 ^ ch) * 0xC2B2_AE3D_27D4_EB4F;

    /// <summary>
    /// The rows that might have a text a pattern matches, of some rows; false when it has no three characters
    /// next to one another to tell by.
    /// </summary>
    public bool TryFind(string pattern, int firstRow, int lastRow, out MatchingRows found)
    {
        found = default;
        if (rows == null)
        {
            return false;
        }

        ReadOnlySpan<int> fewest = [];
        var isFound = false;
        var before = (ulong) start;
        var count = 1;
        for (var index = 0; index <= pattern.Length; index++)
        {
            var ch = index < pattern.Length ? pattern[index] : end;
            if (ch is '*' or '?')
            {
                count = 0;
                continue;
            }

            if (index < pattern.Length)
            {
                if (ch == '~' &&
                    index + 1 < pattern.Length &&
                    pattern[index + 1] is '*' or '?' or '~')
                {
                    index++;
                    ch = pattern[index];
                }

                if (!IsPlain(ch))
                {
                    count = 0;
                    continue;
                }

                ch = char.ToUpperInvariant(ch);
            }

            count++;
            if (count >= few)
            {
                // The five are in no more rows than the three that end them.
                var known = rows.Rows(count >= more ? More(before, ch) : Few(before, ch), firstRow, lastRow);
                if (!isFound ||
                    known.Length < fewest.Length)
                {
                    fewest = known;
                    isFound = true;
                }
            }

            before = before << 16 | ch;
        }

        if (!isFound)
        {
            return false;
        }

        found = new(fewest, others[From(firstRow)..From(lastRow + 1)].ToArray());
        return true;
    }

    int From(int row)
    {
        var place = others.BinarySearch(row);
        return place < 0 ? ~place : place;
    }

    /// <summary>
    /// Whether the characters a pattern takes for this one are those that are the same in upper case. Of all there
    /// are that is not so for eight or nine, the signs for kelvin, ångström and ohm among them.
    /// </summary>
    public static bool IsPlain(char ch) =>
        ch is < '\u10A0' and not '\u03F4' or
            >= '\u2E80' and < '\uA640' or
            >= '\uAC00' and < '\uD7A4';
}
