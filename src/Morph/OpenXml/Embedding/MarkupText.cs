namespace Morph;

/// <summary>Text as XML can hold it.</summary>
static class MarkupText
{
    /// <summary>
    /// <paramref name="text"/> with its markup characters escaped, for between tags or in quotes. What XML has no
    /// way to write, a control character or half a surrogate pair, is left out.
    /// </summary>
    public static StringBuilder AppendEscaped(this StringBuilder markup, ReadOnlySpan<char> text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            var letter = text[i];
            switch (letter)
            {
                case '&':
                    markup.Append("&amp;");
                    break;
                case '<':
                    markup.Append("&lt;");
                    break;
                case '>':
                    markup.Append("&gt;");
                    break;
                case '"':
                    markup.Append("&quot;");
                    break;
                default:
                    if (char.IsHighSurrogate(letter) &&
                        i + 1 < text.Length &&
                        char.IsLowSurrogate(text[i + 1]))
                    {
                        markup.Append(letter).Append(text[++i]);
                    }
                    else if (XmlConvert.IsXmlChar(letter))
                    {
                        markup.Append(letter);
                    }

                    break;
            }
        }

        return markup;
    }

    public static string Escape(string text) =>
        new StringBuilder(text.Length).AppendEscaped(text).ToString();
}
