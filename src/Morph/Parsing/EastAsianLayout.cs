/// <summary>
/// What a paragraph switches off of Word's typography for East Asian text (Word's Paragraph dialog, its
/// Asian Typography tab). All of it is on unless a style or the paragraph says otherwise.
/// </summary>
[Flags]
enum EastAsianLayout
{
    None = 0,

    /// <summary>
    /// <c>w:kinsoku</c> off: a line may start with a closing mark and end with an opening one.
    /// </summary>
    MarksAnywhere = 1,

    /// <summary>
    /// <c>w:wordWrap</c> off: a line may break inside a Latin word, and between any two letters of Hangul.
    /// </summary>
    BreaksWords = 2,

    /// <summary>
    /// <c>w:autoSpaceDE</c> off: no gap between East Asian and Latin letters.
    /// </summary>
    NoLetterGap = 4,

    /// <summary>
    /// <c>w:autoSpaceDN</c> off: no gap between East Asian letters and digits.
    /// </summary>
    NoDigitGap = 8
}
