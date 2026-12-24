namespace Morph;

/// <summary>
/// Makes a Word file of a text file, which is what Word makes of one before it sets it where the document embeds it:
/// a paragraph to a line, in the style Word calls Plain Text and in 10.5pt Courier New whatever that style says. Its
/// markup characters are text like the rest. Asked of Word 16, 2026-12-24.
/// </summary>
static class PlainText
{
    // What it may come to as markup, in characters: an empty line of one is a paragraph of 160.
    const long maxMarkup = 64 << 20;

    const string styleId = "PlainText";
    const string face = """<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="21"/>""";

    // Word's own Plain Text, but for what it says of ligatures and kerning
    const string styles =
        $"""
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="{styleId}"><w:name w:val="Plain Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:color w:val="auto"/><w:sz w:val="21"/></w:rPr></w:style>
        """;

    const string openParagraph = $"""<w:p><w:pPr><w:pStyle w:val="{styleId}"/><w:rPr>{face}</w:rPr></w:pPr>""";
    const string openRun = $"<w:r><w:rPr>{face}</w:rPr>";

    /// <summary>
    /// The Word file. Text that comes to more than any that is read, by its length or by its lines, throws an
    /// <see cref="InvalidDataException"/>.
    /// </summary>
    public static byte[] ToWord(string text)
    {
        var draft = new WordDraft();
        draft.Styles.Markup.Append(styles);
        var markup = draft.Body.Markup;

        // The return and line feed that end a file end its last line, where a line feed by itself starts one more.
        // A file of nothing else is two lines all the same.
        var rest = text.Length > 2 && text.EndsWith("\r\n", StringComparison.Ordinal) ? text.AsSpan(0, text.Length - 2) : text;
        while (true)
        {
            var end = rest.IndexOf('\n');
            var line = end < 0 ? rest : rest[..end];
            AddParagraph(markup, end > 0 && line[^1] == '\r' ? line[..^1] : line);
            if (markup.Length > maxMarkup)
            {
                throw new InvalidDataException("Text too long.");
            }

            if (end < 0)
            {
                return draft.Save();
            }

            rest = rest[(end + 1)..];
        }
    }

    static void AddParagraph(StringBuilder markup, ReadOnlySpan<char> line)
    {
        markup.Append(openParagraph);
        if (line.Length > 0)
        {
            markup.Append(openRun);
            while (line.Length > 0)
            {
                var end = line.IndexOfAnyInRange('\0', '\u001f');
                AddText(markup, end < 0 ? line : line[..end]);
                if (end < 0)
                {
                    break;
                }

                markup.Append(ControlOf(line[end]));
                line = line[(end + 1)..];
            }

            markup.Append("</w:r>");
        }

        markup.Append("</w:p>");
    }

    static void AddText(StringBuilder markup, ReadOnlySpan<char> text)
    {
        if (text.Length > 0)
        {
            markup.Append("""<w:t xml:space="preserve">""").AppendEscaped(text).Append("</w:t>");
        }
    }

    // A return with no line feed after it is a line of the paragraph it is in. The controls not here print nothing.
    static string ControlOf(char control) =>
        control switch
        {
            '\t' => "<w:tab/>",
            '\r' or '\v' => "<w:br/>",
            '\f' => """<w:br w:type="page"/>""",
            '\u001e' => "<w:noBreakHyphen/>",
            '\u001f' => "<w:softHyphen/>",
            _ => ""
        };
}
