/// <summary>
/// SpreadsheetML's escape for a character XML cannot hold (ST_Xstring, ECMA-376 §22.9.2.19): it is
/// written <c>_xHHHH_</c>, its UTF-16 code in hex — a carriage return as <c>_x000D_</c> — and an
/// underscore that would otherwise start one as <c>_x005F_</c>. Cell text, a formula and what it gives,
/// a defined name's formula and a table column's name all carry it.
/// </summary>
static partial class ExcelEscapes
{
    // What the file's text spells one character by, or two halves of one that have lost each other.
    const string unwritable = @"\x00-\x08\x0B-\x1F\uFFFE\uFFFF";

    [GeneratedRegex("_x([0-9A-Fa-f]{4})_", RegexOptions.CultureInvariant)]
    private static partial Regex EscapePattern { get; }

    // An underscore is escaped where what follows, an escape's own underscore included, would read as one.
    [GeneratedRegex(
        @"_(?=x[0-9A-Fa-f]{4}[_\uD800-\uDFFF" + unwritable + "])" +
        "|[" + unwritable + "]" +
        @"|[\uD800-\uDBFF](?![\uDC00-\uDFFF])" +
        @"|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]",
        RegexOptions.CultureInvariant)]
    private static partial Regex UnwritablePattern { get; }

    public static string Decode(string text)
    {
        if (!text.Contains("_x", StringComparison.Ordinal))
        {
            return text;
        }

        return EscapePattern.Replace(text, _ => ((char) int.Parse(_.Groups[1].ValueSpan, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString());
    }

    /// <summary>
    /// The text as the file is to hold it, which <see cref="Decode"/> reads back. A tab and a line feed are
    /// written as they are, as Excel writes them (Excel 16 over COM, 2026-12-24).
    /// </summary>
    public static string Encode(string text) =>
        UnwritablePattern.Replace(text, _ => $"_x{(int) _.Value[0]:X4}_");
}
