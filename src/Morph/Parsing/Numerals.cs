/// <summary>
/// Numbers in letters and in Roman numerals, in capitals, as Office counts lists, pages and notes with them.
/// Asked of Word 16's list numbers and fields and of PowerPoint 16's automatic numbers, which agree at every
/// value up to 32,767 (2026-12-24).
/// </summary>
static class Numerals
{
    const int alphabet = 26;

    // Thirty Z's are 780, and 781 is A again.
    const int mostRepeats = 30;

    // The highest number a list, a page or a note can have in Word. A file can name a higher one, which in Roman
    // numerals would run to millions of M's.
    const int highest = 32767;

    /// <summary>
    /// A letter for each number, each written once more every time the alphabet has run out: Z, AA, BB. A number
    /// under 1 is in figures.
    /// </summary>
    public static string Letters(int number)
    {
        if (number <= 0)
        {
            return number.ToString(CultureInfo.InvariantCulture);
        }

        var letter = (char) ('A' + (number - 1) % alphabet);
        return new(letter, (number - 1) / alphabet % mostRepeats + 1);
    }

    /// <summary>
    /// The number <see cref="Letters"/> writes so, in capitals or not, or null when the letters are not one
    /// repeated.
    /// </summary>
    public static int? LettersValue(CharSpan letters)
    {
        if (letters.Length is 0 or > mostRepeats ||
            !char.IsAsciiLetter(letters[0]) ||
            letters.ContainsAnyExcept(letters[0]))
        {
            return null;
        }

        return (letters.Length - 1) * alphabet + char.ToUpperInvariant(letters[0]) - 'A' + 1;
    }

    /// <summary>
    /// Roman numerals, with an M for every thousand however many there are: 4,000 is MMMM. A number under 1 is in
    /// figures.
    /// </summary>
    public static string Roman(int number)
    {
        if (number is <= 0 or > highest)
        {
            return number.ToString(CultureInfo.InvariantCulture);
        }

        ReadOnlySpan<(int Value, string Numeral)> numerals =
        [
            (1000, "M"),
            (900, "CM"),
            (500, "D"),
            (400, "CD"),
            (100, "C"),
            (90, "XC"),
            (50, "L"),
            (40, "XL"),
            (10, "X"),
            (9, "IX"),
            (5, "V"),
            (4, "IV"),
            (1, "I")
        ];

        var result = new StringBuilder();
        foreach (var (value, numeral) in numerals)
        {
            while (number >= value)
            {
                result.Append(numeral);
                number -= value;
            }
        }

        return result.ToString();
    }
}
