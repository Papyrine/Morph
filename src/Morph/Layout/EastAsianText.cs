/// <summary>
/// Where Word breaks a line of East Asian text and what it leaves between that text and Latin beside it.
/// Read off Word 16's XPS (2026-12-27, MS Mincho and Arial at 10 to 40pt, in columns a letter or part of
/// one wider at a time).
/// <list type="bullet">
/// <item>A line breaks on either side of an ideograph, a kana or a full-width form, with no space there,
/// whatever stands beside it.</item>
/// <item>Hangul breaks as Latin does, at spaces, and so does everything in a run whose East Asian language
/// is Korean.</item>
/// <item>A run in Japanese or Chinese keeps closing marks from the start of a line and opening ones from its
/// end, by a list for each language (<see cref="Marks"/>). One in another language, or in none, keeps no mark
/// from either: "字、" was parted before its comma.</item>
/// <item>A quarter of an em stands between an East Asian letter and a Latin letter or a digit beside it, and
/// none beside a mark.</item>
/// </list>
/// </summary>
static class EastAsianText
{
    // The marks of Word's own lists, asked one by one of 182 that might be on them, each after ten letters and
    // after nine in a column ten wide. The rest of them are listed beside those as Word's dialog has them.
    static readonly Marks japanese = new(
        "!%),.:;?]}¢°’”‰′″℃、。々〉》」』】〕゛゜ゝゞ・ヽヾ！％），．：；？］｝｡｣､･ﾞﾟ￠",
        "$([\\{£¥‘“〈《「『【〔＄（［｛｢￡￥");

    static readonly Marks simplified = new(
        "!%),.:;>?]}¢¨°·ˇˉ―‖’”…‰′″›℃∶、。〃〉》」』】〕〗〞︶︺︾﹀﹄﹚﹜﹞！＂％＇），．：；？］｀｜｝～￠",
        "$([{£¥‘“〈《「『【〔〖〝﹙﹛﹝＄（［｛￡￥");

    static readonly Marks traditional = new(
        "!),.:;?]}¢·’”•‥…‧′╴、。〉》」』】〕〞︰︱︳︴︶︸︺︼︾﹀﹂﹄﹏﹐﹑﹒﹔﹕﹖﹗﹚﹜﹞！），．：；？］｜｝､",
        "([{£¥‘“‵〈《「『【〔〝︵︷︹︻︽︿﹁﹃﹙﹛﹝（｛");

    // Which marks may not start a line, and which may not end one.
    sealed class Marks(string closing, string opening)
    {
        readonly SearchValues<char> closing = SearchValues.Create(closing);
        readonly SearchValues<char> opening = SearchValues.Create(opening);

        public bool Hold(int before, int after) =>
            (after <= char.MaxValue && closing.Contains((char) after)) ||
            (before <= char.MaxValue && opening.Contains((char) before));
    }

    /// <summary>
    /// Whether the text may have a letter in it that this is about. Quick, for the text that has none.
    /// </summary>
    public static bool MayBeIn(CharSpan text) =>
        text.IndexOfAnyInRange('\u2E80', '\uFFEF') >= 0 ||
        text.IndexOfAnyInRange('\u1100', '\u11FF') >= 0;

    /// <summary>
    /// An ideograph, a kana, a bopomofo, one of their marks or a full-width form: a line breaks on either
    /// side of it, and a justified one is spread at it.
    /// </summary>
    public static bool IsWide(int codepoint) =>
        codepoint >= 0x2E80 &&
        GlyphLenders.IsEastAsian(codepoint) &&
        !IsHangul(codepoint) &&
        !IsMark(codepoint);

    /// <summary>
    /// The ideographic space, which hangs past the end of a line as a space does.
    /// </summary>
    public const char Space = '\u3000';

    static bool IsHangul(int codepoint) =>
        codepoint is >= 0x1100 and <= 0x11FF or
            >= 0x3130 and <= 0x318F or
            >= 0xA960 and <= 0xA97F or
            >= 0xAC00 and <= 0xD7FF or
            >= 0xFFA0 and <= 0xFFDC;

    /// <summary>
    /// A wide letter (<see cref="IsWide"/>) or a Hangul one.
    /// </summary>
    public static bool IsOne(int codepoint) =>
        IsWide(codepoint) || IsHangul(codepoint);

    // What is drawn with the letter before it: a combining kana mark, a variation selector
    static bool IsMark(int codepoint) =>
        codepoint is >= 0x302A and <= 0x302F or 0x3099 or 0x309A or >= 0xFE00 and <= 0xFE0F ||
        CharUnicodeInfo.GetUnicodeCategory(codepoint) is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark or UnicodeCategory.Format;

    /// <summary>
    /// Whether a line may break between two characters that stand side by side in a run of
    /// <paramref name="language"/>, its East Asian one.
    /// </summary>
    public static bool Breaks(int before, int after, string? language, EastAsianLayout layout)
    {
        if (IsMark(after) ||
            IsGlue(before) ||
            IsGlue(after))
        {
            return false;
        }

        if ((layout & EastAsianLayout.BreaksWords) == 0 &&
            (IsKorean(language) || (!IsWide(before) && !IsWide(after))))
        {
            return false;
        }

        return (layout & EastAsianLayout.MarksAnywhere) != 0 ||
               MarksOf(language)?.Hold(before, after) != true;
    }

    /// <summary>
    /// Whether Word leaves a quarter of an em between two characters that stand side by side.
    /// </summary>
    public static bool Parts(int before, int after, EastAsianLayout layout) =>
        (IsLetter(before) && IsLatin(after, layout)) ||
        (IsLetter(after) && IsLatin(before, layout));

    /// <summary>
    /// The text in the pieces its lines are made of: each wide letter by itself, with what is drawn with it, and
    /// what stands between two of them whole. Where a paragraph's words may break
    /// (<see cref="EastAsianLayout.BreaksWords"/>), each letter is by itself.
    /// </summary>
    public static IEnumerable<string> Split(string text, EastAsianLayout layout)
    {
        var breaksWords = (layout & EastAsianLayout.BreaksWords) != 0;
        if (!breaksWords &&
            !MayBeIn(text))
        {
            yield return text;
            yield break;
        }

        var start = 0;
        var previous = -1;
        for (var index = 0; index < text.Length;)
        {
            var codepoint = At(text, index);
            if (previous >= 0 &&
                !IsMark(codepoint) &&
                (breaksWords || IsWide(previous) || IsWide(codepoint) || Parts(previous, codepoint, layout)))
            {
                yield return text[start..index];
                start = index;
            }

            if (!IsMark(codepoint))
            {
                previous = codepoint;
            }

            index += codepoint > char.MaxValue ? 2 : 1;
        }

        yield return text[start..];
    }

    /// <summary>
    /// The first character of a text and the last, leaving out what is only drawn with the letter before it.
    /// </summary>
    public static (int First, int Last) Ends(string text)
    {
        var index = text.Length - 1;
        while (index > 0)
        {
            if (char.IsLowSurrogate(text[index]) &&
                char.IsHighSurrogate(text[index - 1]))
            {
                index--;
            }

            if (index == 0 ||
                !IsMark(At(text, index)))
            {
                break;
            }

            index--;
        }

        return (At(text, 0), At(text, index));
    }

    static int At(string text, int index)
    {
        if (char.IsHighSurrogate(text[index]) &&
            index + 1 < text.Length &&
            char.IsLowSurrogate(text[index + 1]))
        {
            return char.ConvertToUtf32(text[index], text[index + 1]);
        }

        return text[index];
    }

    static bool IsLetter(int codepoint) =>
        IsOne(codepoint) &&
        CharUnicodeInfo.GetUnicodeCategory(codepoint) is UnicodeCategory.OtherLetter or UnicodeCategory.ModifierLetter or UnicodeCategory.LetterNumber;

    static bool IsLatin(int codepoint, EastAsianLayout layout)
    {
        if (codepoint >= 0x2E80)
        {
            return false;
        }

        return CharUnicodeInfo.GetUnicodeCategory(codepoint) switch
        {
            UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter => (layout & EastAsianLayout.NoLetterGap) == 0,
            UnicodeCategory.DecimalDigitNumber => (layout & EastAsianLayout.NoDigitGap) == 0,
            _ => false
        };
    }

    // What holds the text on both its sides together: the no-break space and hyphen, and the word joiner
    static bool IsGlue(int codepoint) =>
        codepoint is 0x00A0 or 0x202F or 0x2011 or 0x2060 or 0xFEFF;

    static bool IsKorean(string? language) =>
        Is(language, "ko");

    static Marks? MarksOf(string? language)
    {
        if (Is(language, "ja"))
        {
            return japanese;
        }

        if (!Is(language, "zh"))
        {
            return null;
        }

        return IsTraditional(language!) ? traditional : simplified;
    }

    static bool IsTraditional(string language) =>
        language.Contains("Hant", StringComparison.OrdinalIgnoreCase) ||
        language.EndsWith("-TW", StringComparison.OrdinalIgnoreCase) ||
        language.EndsWith("-HK", StringComparison.OrdinalIgnoreCase) ||
        language.EndsWith("-MO", StringComparison.OrdinalIgnoreCase);

    static bool Is(string? language, string name) =>
        language != null &&
        language.StartsWith(name, StringComparison.OrdinalIgnoreCase) &&
        (language.Length == name.Length || language[name.Length] is '-' or '_');
}
