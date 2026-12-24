/// <summary>
/// The languages a run's text is in (<c>w:lang</c>): one tag for each script Word keeps apart —
/// Latin text (<c>w:val</c>), East Asian text (<c>w:eastAsia</c>) and complex-script, right-to-left
/// text (<c>w:bidi</c>). Each comes down the style chain on its own.
/// </summary>
sealed record LanguageTags(string? Latin, string? EastAsian, string? Complex)
{
    /// <summary>The tags <paramref name="element"/> declares, over those of <paramref name="inherited"/>.</summary>
    public static LanguageTags? Over(LanguageTags? inherited, Languages? element)
    {
        if (element == null)
        {
            return inherited;
        }

        return new(
            Tag(element.Val?.Value) ?? inherited?.Latin,
            Tag(element.EastAsia?.Value) ?? inherited?.EastAsian,
            Tag(element.Bidi?.Value) ?? inherited?.Complex);
    }

    /// <summary>The tags <paramref name="over"/> has, over those of <paramref name="inherited"/>.</summary>
    public static LanguageTags? Over(LanguageTags? inherited, LanguageTags? over)
    {
        if (over == null)
        {
            return inherited;
        }

        return new(
            over.Latin ?? inherited?.Latin,
            over.EastAsian ?? inherited?.EastAsian,
            over.Complex ?? inherited?.Complex);
    }

    static string? Tag(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        return value.Trim();
    }

    /// <summary>
    /// The language of <paramref name="text"/> in a run of these tags: the complex-script tag for a
    /// right-to-left run, the East Asian tag for text in an East Asian script, the Latin tag otherwise.
    /// </summary>
    public string? For(string text, bool rightToLeft)
    {
        if (rightToLeft &&
            Complex != null)
        {
            return Complex;
        }

        if (EastAsian != null &&
            text.Any(IsEastAsian))
        {
            return EastAsian;
        }

        return Latin;
    }

    // CJK ideographs and punctuation, kana, Hangul and the full-width forms.
    static bool IsEastAsian(char ch) =>
        ch is >= '　' and <= '鿿' or >= '가' and <= '힯' or >= '豈' and <= '﫿' or >= '＀' and <= '￯';
}
