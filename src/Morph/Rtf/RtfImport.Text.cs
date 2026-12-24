namespace Morph;

partial class RtfImport
{
    readonly ArrayBufferWriter<byte> bytes = new();

    // How many characters are yet to be passed over, which stand in for the Unicode before them
    int fallback;

    // Text comes in pieces, some of its bytes written out in hexadecimal, and a character of two bytes may be cut
    // between them: so it is gathered until something else is read.
    void AddBytes()
    {
        var read = reader.Bytes;
        if (fallback > 0)
        {
            var passed = Math.Min(fallback, read.Length);
            fallback -= passed;
            read = read[passed..];
        }

        bytes.Write(read);
    }

    void EndText()
    {
        if (bytes.WrittenCount == 0)
        {
            return;
        }

        var text = Decode(bytes.WrittenSpan, state.TextFont);
        bytes.ResetWrittenCount();
        if (look.FontOf(state.TextFont) is {Charset: symbols} font)
        {
            AddSymbols(text, font.Name);
        }
        else
        {
            AddText(text);
        }
    }

    // The characters of a symbol font, which mean nothing in another
    void AddSymbols(string text, string font)
    {
        foreach (var letter in text)
        {
            if (letter >= 0xF021)
            {
                AddMark(SymbolMarkup(font, letter));
            }
            else
            {
                AddText(letter == 0xF020 ? " " : [letter]);
            }
        }
    }

    static string SymbolMarkup(string font, int code) =>
        $"""<w:sym w:font="{MarkupText.Escape(font)}" w:char="{code:X4}"/>""";

    void AddLetter(string letter)
    {
        if (fallback > 0)
        {
            fallback--;
            return;
        }

        AddText(letter);
    }

    void AddLetter(char letter)
    {
        if (look.FontOf(state.TextFont) is {Charset: symbols} font)
        {
            AddSymbols(letter.ToString(), font.Name);
        }
        else
        {
            AddText([letter]);
        }
    }

    void AddText(ReadOnlySpan<char> text)
    {
        if (state.Character.Deleted)
        {
            return;
        }

        while (!text.IsEmpty)
        {
            // A tab as a byte is the same as a \tab
            var stop = text.IndexOf('\t');
            var piece = stop < 0 ? text : text[..stop];
            if (!piece.IsEmpty)
            {
                var run = OpenRun();
                if (!story.IsInText)
                {
                    run.Append("""<w:t xml:space="preserve">""");
                    story.IsInText = true;
                }

                // Half a surrogate pair waits for the other half, which is a word of its own
                AppendJoined(run, piece);
                Count(piece.Length);
            }

            if (stop < 0)
            {
                break;
            }

            AddMark("<w:tab/>");
            text = text[(stop + 1)..];
        }
    }

    char highHalf;

    void AppendJoined(StringBuilder run, ReadOnlySpan<char> text)
    {
        if (highHalf != default &&
            char.IsLowSurrogate(text[0]))
        {
            run.Append(highHalf).Append(text[0]);
            text = text[1..];
        }

        highHalf = default;
        if (text.IsEmpty)
        {
            return;
        }

        run.AppendEscaped(text);
        if (char.IsHighSurrogate(text[^1]))
        {
            highHalf = text[^1];
        }
    }

    // What stands in a run beside its text
    void AddMark(string markup)
    {
        if (state.Character.Deleted)
        {
            return;
        }

        var run = OpenRun();
        EndRunText();
        run.Append(markup);
        Count(markup.Length);
    }

    // A picture, in a run of its own
    void AddApart(string markup)
    {
        if (state.Character.Deleted)
        {
            return;
        }

        EndRunText();
        story.Runs.Add((state.Character, state.Link, new(markup)));
        story.Runs.Add((state.Character, state.Link, new()));
    }

    void EndRunText()
    {
        highHalf = default;
        if (story.IsInText)
        {
            story.Runs[^1].Markup.Append("</w:t>");
            story.IsInText = false;
        }
    }

    // The run the state's look goes on, or a new one for a look of its own
    StringBuilder OpenRun()
    {
        if (story.Runs is [.., var last] &&
            last.Link == state.Link &&
            last.Look == state.Character)
        {
            return last.Markup;
        }

        EndRunText();
        var markup = new StringBuilder();
        story.Runs.Add((state.Character, state.Link, markup));
        return markup;
    }

    void EndParagraph(int nesting, string section = "")
    {
        nesting = Math.Min(nesting, story.IsBox ? maxTablesInShape : maxTables);
        while (story.Tables.Count > nesting)
        {
            EndTable();
        }

        while (story.Tables.Count < nesting)
        {
            story.Tables.Add(new());
        }

        EndRunText();
        var format = state.Paragraph;
        var (character, below) = LookBelow(format);
        var markup = story.Blocks;
        var start = markup.Length;
        markup.Append("<w:p><w:pPr>");
        if (styles.ContainsKey(format.Style) &&
            format.Style != 0)
        {
            markup.Append($"""<w:pStyle w:val="S{format.Style}"/>""");
        }

        look.AppendParagraph(markup, format, below);
        markup.Append("<w:rPr>");
        AppendLook(markup, state.Character, character);
        markup.Append("</w:rPr>").Append(section).Append("</w:pPr>").Append(story.Bookmarks);
        story.Bookmarks.Clear();
        string? link = null;
        foreach (var run in story.Runs.Where(_ => _.Markup.Length > 0))
        {
            if (run.Link != link)
            {
                EndLink(markup, link);
                link = run.Link;
                if (link != null)
                {
                    markup.Append(link[0] == '#' ? "<w:hyperlink w:anchor=\"" : "<w:hyperlink r:id=\"")
                        .AppendEscaped(link.AsSpan().TrimStart('#'))
                        .Append("\">");
                }
            }

            markup.Append("<w:r><w:rPr>");
            AppendLook(markup, run.Look, character);
            markup.Append("</w:rPr>").Append(run.Markup).Append("</w:r>");
        }

        EndLink(markup, link);
        markup.Append("</w:p>");
        Count(markup.Length - start);
        story.Runs.Clear();
        story.NoteMark = null;
        story.LastList = format.List;

        static void EndLink(StringBuilder markup, string? link)
        {
            if (link != null)
            {
                markup.Append("</w:hyperlink>");
            }
        }
    }

    // What a paragraph's style, or the style of the table it is in, makes of its text and of itself: it says of
    // itself only what differs from that.
    (RtfCharacter Character, RtfParagraph Paragraph) LookBelow(RtfParagraph format)
    {
        var style = styles.GetValueOrDefault(format.Style) ?? styles.GetValueOrDefault(0) ?? WordNormal;
        var (character, paragraph) = (style.Character, style.Paragraph);
        if (format.Style == 0 &&
            tableStyles.TryGetValue(format.TableStyle, out var table) &&
            !table.IsPlainTable)
        {
            (character, paragraph) = (table.Character, table.Paragraph);
            foreach (var (parts, part) in table.Parts)
            {
                if ((format.TableParts & parts) == parts)
                {
                    character = part.Character.Over(character, Plain);
                }
            }
        }

        // A paragraph in a list stands where the list's level does
        if (format.List != paragraph.List &&
            levels.TryGetValue((format.List, format.ListLevel), out var level))
        {
            paragraph = paragraph with
            {
                Left = level.Left,
                First = level.First
            };
        }

        return (character, paragraph);
    }

    void AppendLook(StringBuilder markup, RtfCharacter character, RtfCharacter below)
    {
        if (characterStyles.TryGetValue(character.Style, out var style))
        {
            markup.Append($"""<w:rStyle w:val="C{character.Style}"/>""");
            below = style.Character.Over(below, Plain);
        }

        look.AppendCharacter(markup, character, below);
    }

    // The story's last paragraph, where nothing ends it, and the tables it ends in
    void EndStory()
    {
        EndText();
        if (story.Runs.Count > 0)
        {
            EndParagraph(state.Paragraph.Nesting);
        }

        while (story.Tables.Count > 0)
        {
            EndTable();
        }

        if (story.Wrapping != null)
        {
            story.Part.Markup.Append(story.Wrapping);
        }
    }

    // A code page's bytes as text, by the character set of the font they are in
    string Decode(ReadOnlySpan<byte> text, int font)
    {
        var known = look.FontOf(font);
        if (known.Charset == symbols)
        {
            return string.Create(
                text.Length,
                text,
                (letters, source) =>
                {
                    for (var i = 0; i < letters.Length; i++)
                    {
                        // Where a symbol font's characters are in Unicode
                        letters[i] = (char) (source[i] < ' ' ? source[i] : 0xF000 + source[i]);
                    }
                });
        }

        return Ascii.IsValid(text)
            ? Encoding.ASCII.GetString(text)
            : EncodingOf(known).GetString(text);
    }

    const int symbols = 2;

    // The document's own code page, which \ansicpg names
    int codePage = 1252;

    readonly Dictionary<int, Encoding> encodings = [];

    // Word reads text whose font names no character set, or the default one, in the code page of the Windows it
    // runs on, whatever \ansicpg says (Word 16, 2026-12-24). The file's own is what its writer read it in.
    Encoding EncodingOf(RtfFont font)
    {
        var page = font.CodePage ?? font.Charset switch
        {
            0 => 1252,
            77 => 10000,
            128 => 932,
            129 => 949,
            130 => 1361,
            134 => 936,
            136 => 950,
            161 => 1253,
            162 => 1254,
            163 => 1258,
            177 => 1255,
            178 => 1256,
            186 => 1257,
            204 => 1251,
            222 => 874,
            238 => 1250,
            255 => 437,
            _ => codePage
        };
        if (!encodings.TryGetValue(page, out var encoding))
        {
            encoding = EmbeddedCharset.CodePage(page) ?? EmbeddedCharset.CodePage(1252)!;
            encodings.Add(page, encoding);
        }

        return encoding;
    }
}
