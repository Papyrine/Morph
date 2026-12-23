/// <summary>
/// What a TOC field's instruction asks for, as far as <see cref="DocumentEditor.UpdateContents"/> can
/// answer it: a table of contents by heading, outline level and style, and a table of figures by caption.
///
/// What each switch lists was probed over COM (Word 16.0.20625, 2026-12-24: a document of headings,
/// captions and custom styles, its field updated with each instruction in turn), and
/// <c>ContentsFieldTests</c> holds the answers.
/// </summary>
sealed record ContentsInstruction
{
    /// <summary>The levels listed, by heading style and by outline level: 1 to 9 unless <c>\o</c> says.</summary>
    public (int From, int To) Levels { get; private init; } = (1, 9);

    /// <summary>
    /// Whether the headings are listed: asked for by <c>\o</c>, and what a table asking for nothing else has.
    /// </summary>
    public bool Headings { get; private init; }

    /// <summary>
    /// Whether a paragraph with an outline level is listed with the headings, whatever its style
    /// (<c>\u</c>). Beside captions, <c>\u</c> without <c>\o</c> lists nothing more.
    /// </summary>
    public bool Outlined { get; private init; }

    /// <summary>The styles listed besides, by name, and the level each is listed at (<c>\t</c>).</summary>
    public IReadOnlyDictionary<string, int> Styles { get; private init; } = new Dictionary<string, int>();

    /// <summary>What the captions listed are numbered as: the name in their SEQ fields (<c>\c</c>, <c>\a</c>).</summary>
    public string? Caption { get; private init; }

    /// <summary>Whether a caption is listed without its label and number (<c>\a</c>).</summary>
    public bool Unlabelled { get; private init; }

    /// <summary>The bookmark that holds what is listed (<c>\b</c>), or null for the whole body.</summary>
    public string? Bookmark { get; private init; }

    /// <summary>Whether each entry links to what it lists (<c>\h</c>).</summary>
    public bool Linked { get; private init; }

    /// <summary>Whether the page numbers are hidden in Web Layout (<c>\z</c>).</summary>
    public bool WebHidden { get; private init; }

    /// <summary>Whether a line break stays one in the entry, which has a space for it otherwise (<c>\x</c>).</summary>
    public bool Broken { get; private init; }

    /// <summary>The levels whose entries have no page number (<c>\n</c>).</summary>
    public (int From, int To)? Unnumbered { get; private init; }

    /// <summary>
    /// Reads an instruction, or gives null for one that asks for what is not done here, whose table can
    /// only be left as it is: a list of TC fields (<c>\f</c>, <c>\l</c>), chapter numbers (<c>\s</c>,
    /// <c>\d</c>), a separator of its own (<c>\p</c>), a switch there is none of.
    /// </summary>
    public static ContentsInstruction? Read(string text)
    {
        var words = Words(text);
        if (words.Count == 0 ||
            !Is(words[0], "TOC"))
        {
            return null;
        }

        var contents = new ContentsInstruction();
        var headings = false;
        var outlined = false;
        for (var i = 1; i < words.Count; i++)
        {
            if (words[i] is not {Quoted: false, Text: ['\\', var name]})
            {
                return null;
            }

            string? argument = null;
            if (i + 1 < words.Count &&
                words[i + 1] is var following &&
                (following.Quoted || !following.Text.StartsWith('\\')))
            {
                argument = following.Text;
                i++;
            }

            switch (char.ToLowerInvariant(name))
            {
                case 'o':
                    headings = true;
                    if (argument != null)
                    {
                        if (Range(argument) is not { } levels)
                        {
                            return null;
                        }

                        contents = contents with
                        {
                            Levels = levels
                        };
                    }

                    break;
                case 'n':
                    if ((argument == null ? (1, 9) : Range(argument)) is not { } unnumbered)
                    {
                        return null;
                    }

                    contents = contents with
                    {
                        Unnumbered = unnumbered
                    };
                    break;
                case 'c' or 'a' when argument is {Length: > 0} &&
                                     contents.Caption == null:
                    contents = contents with
                    {
                        Caption = argument,
                        Unlabelled = name is 'a' or 'A'
                    };
                    break;
                case 'b' when argument is {Length: > 0}:
                    contents = contents with
                    {
                        Bookmark = argument
                    };
                    break;
                case 't' when argument != null &&
                              Named(argument) is { } styles:
                    contents = contents with
                    {
                        Styles = styles
                    };
                    break;

                // How the field is written when it is updated, which a table's entries are not touched by.
                case '*' when argument != null:
                    break;
                case 'u' when argument == null:
                    outlined = true;
                    break;
                case 'h' when argument == null:
                    contents = contents with
                    {
                        Linked = true
                    };
                    break;
                case 'z' when argument == null:
                    contents = contents with
                    {
                        WebHidden = true
                    };
                    break;
                case 'x' when argument == null:
                    contents = contents with
                    {
                        Broken = true
                    };
                    break;

                // Keeps a heading's tabs, which Word does without it too. An entry here has a space for one.
                case 'w' when argument == null:
                    break;
                default:
                    return null;
            }
        }

        // Word finds nothing at all by \t beside a \u without \o, and says so in place of the table: a
        // table that asks for it is better left as it is.
        if (outlined &&
            !headings &&
            contents.Styles.Count > 0)
        {
            return null;
        }

        headings |= contents.Caption == null &&
                    contents.Styles.Count == 0;
        return contents with
        {
            Headings = headings,
            Outlined = headings && outlined
        };
    }

    /// <summary>
    /// Whether a field numbers a caption of this kind: <c>SEQ Figure</c>, whatever its case. One that hides
    /// its number (<c>\h</c>) is a reference to it, and is not listed.
    /// </summary>
    public bool Numbers(string instruction)
    {
        var words = Words(instruction);
        return words.Count > 1 &&
               Is(words[0], "SEQ") &&
               string.Equals(words[1].Text, Caption, StringComparison.OrdinalIgnoreCase) &&
               !words.Any(_ => Is(_, "\\h"));
    }

    static bool Is((string Text, bool Quoted) word, string text) =>
        !word.Quoted &&
        string.Equals(word.Text, text, StringComparison.OrdinalIgnoreCase);

    // An instruction's words, and what it quotes as one, a backslash in quotes escaping what follows it.
    static List<(string Text, bool Quoted)> Words(string instruction)
    {
        var words = new List<(string, bool)>();
        var word = new StringBuilder();
        for (var i = 0; i < instruction.Length; i++)
        {
            if (char.IsWhiteSpace(instruction[i]))
            {
                continue;
            }

            word.Clear();
            var quoted = instruction[i] == '"';
            if (quoted)
            {
                for (i++; i < instruction.Length && instruction[i] != '"'; i++)
                {
                    if (instruction[i] == '\\' &&
                        i + 1 < instruction.Length)
                    {
                        i++;
                    }

                    word.Append(instruction[i]);
                }
            }
            else
            {
                for (; i < instruction.Length && !char.IsWhiteSpace(instruction[i]) && instruction[i] != '"'; i++)
                {
                    word.Append(instruction[i]);
                }

                // What ended the word is the next one's.
                i--;
            }

            words.Add((word.ToString(), quoted));
        }

        return words;
    }

    // The levels "1-3" names.
    static (int From, int To)? Range(string text)
    {
        if (text.Split('-') is [var first, var last] &&
            Level(first) is { } from &&
            Level(last) is { } to)
        {
            return (from, to);
        }

        return null;
    }

    static int? Level(string text)
    {
        if (int.TryParse(text, NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite, CultureInfo.InvariantCulture, out var level) &&
            level is >= 1 and <= 9)
        {
            return level;
        }

        return null;
    }

    // The styles "Clause,1,Other Clause,2" names. The separator is the list separator of the machine Word
    // wrote the field on, a semicolon where a comma is the decimal's.
    static Dictionary<string, int>? Named(string text)
    {
        var parts = text.Split(text.Contains(';') ? ';' : ',').Select(_ => _.Trim()).ToList();
        if (parts[^1].Length == 0)
        {
            parts.RemoveAt(parts.Count - 1);
        }

        if (parts.Count == 0 ||
            parts.Count % 2 != 0)
        {
            return null;
        }

        var styles = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < parts.Count; i += 2)
        {
            if (Level(parts[i + 1]) is not { } level)
            {
                return null;
            }

            styles[parts[i]] = level;
        }

        return styles;
    }
}
