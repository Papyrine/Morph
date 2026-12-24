/// <summary>
/// Renders a page number in a PAGE field's <c>\*</c> switch vocabulary — <c>roman</c> / <c>Roman</c>,
/// <c>alphabetic</c> / <c>Alphabetic</c> (upper-case switch names map onto the same two) — which is
/// also how the parser stores a section's <c>w:pgNumType/@w:fmt</c>. Anything else is decimal.
/// </summary>
static class PageNumberFormatting
{
    public static string Format(int number, string? format)
    {
        if (string.IsNullOrEmpty(format))
        {
            return number.ToString(CultureInfo.InvariantCulture);
        }

        var upper = char.IsUpper(format[0]);
        return format.ToLowerInvariant() switch
        {
            "roman" => upper ? Numerals.Roman(number) : Numerals.Roman(number).ToLowerInvariant(),
            "alphabetic" => upper ? Numerals.Letters(number) : Numerals.Letters(number).ToLowerInvariant(),
            _ => number.ToString(CultureInfo.InvariantCulture)
        };
    }
}
