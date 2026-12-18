/// <summary>
/// SpreadsheetML's escape for a character XML cannot hold (ST_Xstring, ECMA-376 §22.9.2.19): it is
/// written <c>_xHHHH_</c>, its UTF-16 code in hex — a carriage return as <c>_x000D_</c> — and an
/// underscore that would otherwise start one as <c>_x005F_</c>. Cell text and a table column's name
/// both carry it.
/// </summary>
static partial class ExcelEscapes
{
    [GeneratedRegex("_x([0-9A-Fa-f]{4})_", RegexOptions.CultureInvariant)]
    private static partial Regex EscapePattern { get; }

    public static string Decode(string text)
    {
        if (!text.Contains("_x", StringComparison.Ordinal))
        {
            return text;
        }

        return EscapePattern.Replace(text, _ => ((char) int.Parse(_.Groups[1].ValueSpan, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString());
    }
}
