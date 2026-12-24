namespace Morph;

partial class RtfImport
{
    readonly Stack<RtfField> fields = new();

    // A field with nothing worked out for it, which the reader of the Word file does
    void AddField(string instruction)
    {
        AddMark("""<w:fldChar w:fldCharType="begin"/>""");
        AddInstruction(instruction);
        AddMark("""<w:fldChar w:fldCharType="separate"/>""");
        AddMark("""<w:fldChar w:fldCharType="end"/>""");
    }

    void AddInstruction(string instruction) =>
        AddMark($"""<w:instrText xml:space="preserve">{MarkupText.Escape(instruction)}</w:instrText>""");

    void ReadInstruction()
    {
        var instruction = ReadText(state.TextFont, true);
        if (fields.Count == 0)
        {
            return;
        }

        var field = fields.Peek();
        if (field is not {Begun: false, Drawn: false, Link: null})
        {
            return;
        }

        var words = WordsOf(instruction);
        if (words is ["HYPERLINK", ..])
        {
            field.Link = LinkOf(words);
        }
        else if (words is ["SYMBOL", var number, ..] &&
                 SymbolOf(number, words) is { } symbol)
        {
            field.Drawn = true;
            AddMark(symbol);
        }

        if (field is {Drawn: false, Link: null})
        {
            field.Begun = true;
            AddMark("""<w:fldChar w:fldCharType="begin"/>""");
            AddInstruction(instruction);
        }
    }

    // Whether the field's result is text like any other. A symbol is drawn from its instruction.
    bool StartResult()
    {
        if (fields.Count == 0)
        {
            return true;
        }

        var field = fields.Peek();
        if (field.Drawn)
        {
            return false;
        }

        if (field is {Begun: true, Parted: false})
        {
            field.Parted = true;
            AddMark("""<w:fldChar w:fldCharType="separate"/>""");
        }

        if (field.Link != null)
        {
            state = state with
            {
                Link = field.Link
            };
        }

        return true;
    }

    void EndField()
    {
        if (fields.Pop().Begun)
        {
            AddMark("""<w:fldChar w:fldCharType="end"/>""");
        }
    }

    // The words of an instruction, one in quotes whole, and its first in capitals
    static List<string> WordsOf(string instruction)
    {
        var words = InstructionWord
            .Matches(instruction)
            .Select(_ => _.Groups["quoted"].Success ? _.Groups["quoted"].Value : _.Value)
            .ToList();
        if (words.Count > 0)
        {
            words[0] = words[0].ToUpperInvariant();
        }

        return words;
    }

    // The relationship to the address a HYPERLINK names, or a place in the document after a #
    string? LinkOf(List<string> words)
    {
        string? address = null;
        string? place = null;
        for (var i = 1; i < words.Count; i++)
        {
            switch (words[i])
            {
                case "\\l" when i + 1 < words.Count:
                    place = words[++i];
                    break;

                // Its tip and its frame
                case "\\o" or "\\t":
                    i++;
                    break;
                case ['\\', ..]:
                    break;
                default:
                    address ??= words[i];
                    break;
            }
        }

        if (string.IsNullOrEmpty(address))
        {
            return string.IsNullOrEmpty(place) ? null : "#" + place;
        }

        // language=uri
        var target = place == null ? address : $"{address}#{place}";
        return Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out var uri)
            ? WordDraft.AddLink(story.Part, uri)
            : null;
    }

    static string? SymbolOf(string number, List<string> words)
    {
        var isHex = number.StartsWith("0x", StringComparison.OrdinalIgnoreCase);
        var font = words.IndexOf("\\f");
        if (font < 0 ||
            font + 1 == words.Count ||
            !int.TryParse(isHex ? number[2..] : number, isHex ? NumberStyles.HexNumber : NumberStyles.Integer, CultureInfo.InvariantCulture, out var code) ||
            code is < ' ' or > char.MaxValue)
        {
            return null;
        }

        return SymbolMarkup(words[font + 1], code < 256 ? code + 0xF000 : code);
    }

    // The bookmarks are numbered as they are met, and one's end is known by its name
    readonly Dictionary<string, int> bookmarks = [];

    void ReadBookmark(bool isStart)
    {
        var name = ReadText(state.TextFont, false).Trim();
        if (name.Length == 0)
        {
            return;
        }

        if (isStart)
        {
            var id = bookmarks.Count + 1;
            if (bookmarks.TryAdd(name, id))
            {
                story.Bookmarks.Append($"""<w:bookmarkStart w:id="{id}" w:name="{MarkupText.Escape(name)}"/>""");
            }
        }
        else if (bookmarks.TryGetValue(name, out var id))
        {
            story.Bookmarks.Append($"""<w:bookmarkEnd w:id="{id}"/>""");
        }
    }

    // The text of a group to its end, whatever it looks like. Of a field in it, with withoutInstructions, the
    // result alone.
    string ReadText(int font, bool withoutInstructions)
    {
        var text = new StringBuilder();
        var pieces = new ArrayBufferWriter<byte>();
        var depth = 1;
        var passed = 0;
        while (depth > 0 &&
               reader.Read())
        {
            if (reader.Token is RtfToken.Text or RtfToken.Byte)
            {
                var read = reader.Bytes;
                var skipped = Math.Min(passed, read.Length);
                passed -= skipped;
                pieces.Write(read[skipped..]);
                continue;
            }

            text.Append(Decode(pieces.WrittenSpan, font));
            pieces.ResetWrittenCount();
            switch (reader.Token)
            {
                case RtfToken.Open:
                    depth++;
                    passed = 0;
                    break;
                case RtfToken.Close:
                    depth--;
                    passed = 0;
                    break;
                case RtfToken.Word when reader.Word == "*":
                    reader.SkipGroup();
                    depth--;
                    break;
                case RtfToken.Word when reader.Word == "u":
                    text.Append((char) Number);
                    passed = state.Fallback;
                    break;
                case RtfToken.Word when withoutInstructions && reader.Word == "fldinst":
                    reader.SkipGroup();
                    depth--;
                    break;
                case RtfToken.Word when LetterOf(reader.Word) is { } letter:
                    if (passed > 0)
                    {
                        passed--;
                    }
                    else
                    {
                        text.Append(letter);
                    }

                    break;
            }
        }

        return text.ToString();
    }

    [GeneratedRegex("""
                    "(?<quoted>[^"]*)"|[^\s"]+
                    """)]
    private static partial Regex InstructionWord { get; }
}
