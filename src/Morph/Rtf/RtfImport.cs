namespace Morph;

/// <summary>
/// Reads RTF into a Word file, which is what Word makes of it before it sets it where the document embeds it:
/// the RTF of Word, WordPad and Outlook, with its fonts, colours, styles, lists, tables, pictures, fields, notes
/// and sections. What is said by a word this does not know is left out, and so is the group a <c>\*</c> marks as
/// one to pass over.
///
/// It goes through the file once, from the first byte to the last, and down into no group: what a group's end puts
/// back stands on a stack of its own.
/// </summary>
sealed partial class RtfImport
{
    // Far past what any writer nests. Word's own files stay under 20.
    const int maxDepth = 1000;

    // What all of it may come to as markup, in characters: a paragraph of two bytes can say as much as the forty
    // control words before it, and be there a million times.
    const long maxMarkup = 64 << 20;

    readonly RtfReader reader;
    readonly RtfMarkup look = new();
    readonly WordDraft draft = new();
    readonly Stack<RtfState> states = new();
    RtfStory story;
    RtfState state;
    long written;

    RtfImport(byte[] file)
    {
        reader = new(file);
        story = new(draft.Body);
        state = new(Plain, PlainParagraph);
    }

    /// <summary>
    /// The Word file, or null for a file that is no RTF. One nested deeper or that comes to more than any writer's
    /// throws an <see cref="InvalidDataException"/>.
    /// </summary>
    public static byte[]? ToWord(byte[] file)
    {
        if (!RtfReader.IsRtf(file))
        {
            return null;
        }

        var import = new RtfImport(file);
        import.ReadGroups();
        import.EndStory();
        import.draft.Body.Markup.Append(import.SectionMarkup());
        import.WriteStyles();
        import.WriteLists();
        return import.draft.Save();
    }

    void ReadGroups()
    {
        // Whether the word is the first after a \*
        var isOptional = false;

        // The group after an \upr, which says in the file's code page what the next says in Unicode
        var skipsNext = false;
        while (reader.Read())
        {
            if (reader.Token is RtfToken.Text or RtfToken.Byte)
            {
                AddBytes();
                isOptional = false;
                continue;
            }

            EndText();
            switch (reader.Token)
            {
                case RtfToken.Open when skipsNext:
                    reader.SkipGroup();
                    skipsNext = false;
                    break;
                case RtfToken.Open:
                    if (states.Count >= maxDepth)
                    {
                        throw new InvalidDataException("RTF nested too deep.");
                    }

                    states.Push(state);
                    state = state with
                    {
                        Ending = RtfEnding.Nothing
                    };
                    fallback = 0;
                    break;
                case RtfToken.Close:
                    EndGroup();
                    if (states.Count == 0)
                    {
                        return;
                    }

                    break;
                case RtfToken.Word when reader.Word == "*":
                    isOptional = true;
                    continue;
                case RtfToken.Word when reader.Word == "upr":
                    skipsNext = true;
                    break;
                case RtfToken.Word:
                    if (!ReadDestination(isOptional))
                    {
                        ReadWord();
                    }

                    break;
            }

            isOptional = false;
        }

        // A file cut short ends where it is cut, and all its groups with it
        while (states.Count > 0)
        {
            EndGroup();
        }
    }

    void EndGroup()
    {
        fallback = 0;
        switch (state.Ending)
        {
            case RtfEnding.Field:
                EndField();
                break;
            case RtfEnding.Story:
                EndStory();
                story = story.Above!;
                break;
            case RtfEnding.Shape:
                EndShape();
                break;
        }

        if (states.Count > 0)
        {
            state = states.Pop();
        }
    }

    // Whether the word begins a group that is something other than text, which is read here. All but a few of them
    // are read to their end, and the group is left with it.
    bool ReadDestination(bool isOptional)
    {
        switch (reader.Word)
        {
            case "fonttbl":
                ReadFonts();
                break;
            case "colortbl":
                ReadColors();
                break;
            case "stylesheet":
                ReadStyles();
                break;
            case "defchp" or "defpap":
                ReadDefaults(reader.Word == "defchp");
                break;
            case "listtable":
                ReadLists();
                break;
            case "listoverridetable":
                ReadNumberings();
                break;
            case "pn":
                var list = ReadOldList();
                EndGroup();
                state = state with
                {
                    Paragraph = state.Paragraph with
                    {
                        List = list,
                        ListLevel = 0
                    }
                };
                return true;
            case "pict":
                ReadPicture();
                break;
            case "fldinst":
                ReadInstruction();
                break;
            case "bkmkstart":
            case "bkmkend":
                ReadBookmark(reader.Word == "bkmkstart");
                break;
            case "field":
                fields.Push(new());
                state = state with
                {
                    Ending = RtfEnding.Field
                };
                return true;
            case "fldrslt":
                if (!StartResult())
                {
                    reader.SkipGroup();
                    break;
                }

                return true;
            case "footnote":
                if (!StartNote())
                {
                    reader.SkipGroup();
                    break;
                }

                return true;
            case "header" or "headerl" or "headerr" or "headerf" or "footer" or "footerl" or "footerr" or "footerf":
                if (!StartBand(reader.Word))
                {
                    reader.SkipGroup();
                    break;
                }

                return true;
            case "shp" or "shpgrp":
                if (!StartShape(reader.Word == "shpgrp"))
                {
                    reader.SkipGroup();
                    break;
                }

                return true;
            case "sp":
                ReadShapeProperty();
                break;
            case "shptxt":
                if (!StartShapeText())
                {
                    reader.SkipGroup();
                    break;
                }

                return true;
            case "nesttableprops":
                state = state with
                {
                    InNestedRow = true
                };
                return true;

            // What holds text all the same: the picture itself of a picture's group, the Unicode of an \upr's, the
            // picture an object is drawn as, an equation as a picture, what a shape is.
            case "shppict" or "ud" or "result" or "mmathPict" or "shpinst":
                return true;

            // What the file is, what older readers are to print instead, and what is not printed. The entries of
            // an index and a table of contents are not among them: they are text, which their writer hides.
            case "info" or "pntext" or "listtext" or "nonshppict" or "nonesttables" or "comment" or "mmathPr" or
                "mmath" or "ftnsep" or "ftnsepc" or "ftncn" or "aftnsep" or "aftnsepc" or "aftncn" or "template" or
                "txe" or "rxe" or "shprslt" or "do" or "filetbl" or "revtbl" or "private" or "objdata" or
                "objclass" or "objname" or "keycode":
                reader.SkipGroup();
                break;
            default:
                if (!isOptional)
                {
                    return false;
                }

                reader.SkipGroup();
                break;
        }

        EndGroup();
        return true;
    }

    // A control word that stands in text
    void ReadWord()
    {
        var word = reader.Word;
        if (LetterOf(word) is { } letter)
        {
            AddLetter(letter);
            return;
        }

        fallback = 0;
        switch (word)
        {
            case "u":
                AddLetter((char) (reader.Parameter ?? 0));
                fallback = state.Fallback;
                break;
            case "uc":
                state = state with
                {
                    Fallback = Math.Max(reader.Parameter ?? 1, 0)
                };
                break;
            case "tab":
                AddMark("<w:tab/>");
                break;
            case "line":
                AddMark("<w:br/>");
                break;
            case "lbr":
                AddMark($"""<w:br w:type="textWrapping" w:clear="{reader.Parameter switch { 1 => "left", 2 => "right", 3 => "all", _ => "none" }}"/>""");
                break;
            case "-":
                AddMark("<w:softHyphen/>");
                break;
            case "_":
                AddMark("<w:noBreakHyphen/>");
                break;
            case "page" when !IsInTable:
                AddMark("""<w:br w:type="page"/>""");
                break;
            case "column" when !IsInTable:
                AddMark("""<w:br w:type="column"/>""");
                break;
            case "chpgn":
                AddField("PAGE");
                break;
            case "chftn":
                AddNoteMark();
                break;
            case "par":
                EndParagraph(state.Paragraph.Nesting);
                break;
            case "sect":
                EndSection();
                break;
            case "cell":
                EndCell(1);
                break;
            case "nestcell":
                EndCell(Math.Max(state.Paragraph.Nesting, 2));
                break;
            case "row":
                EndRow(1);
                break;
            case "nestrow":
                EndRow(Math.Max(story.Tables.Count, 2));
                break;
            default:
                Format();
                break;
        }
    }

    // What the word says of the look of what is after it: text, a paragraph, a row or a section
    bool Format() =>
        FormatDocument() ||
        FormatCharacter() ||
        FormatBorder() ||
        FormatParagraph() ||
        FormatRow() ||
        FormatShape() ||
        FormatSection();

    int Number => reader.Parameter ?? 0;

    // A word that turns something on, or with a 0 after it off
    bool IsOn => reader.Parameter != 0;

    bool IsInTable => state.Paragraph.Nesting > 0;

    void Count(long characters)
    {
        written += characters;
        if (written > maxMarkup)
        {
            throw new InvalidDataException("RTF that comes to too much.");
        }
    }

    static string? LetterOf(string word) =>
        word switch
        {
            "~" => "\u00A0",
            "{" => "{",
            "}" => "}",
            "\\" => "\\",
            "emdash" => "\u2014",
            "endash" => "\u2013",
            "emspace" => "\u2003",
            "enspace" => "\u2002",
            "bullet" => "\u2022",
            "lquote" => "\u2018",
            "rquote" => "\u2019",
            "ldblquote" => "\u201C",
            "rdblquote" => "\u201D",
            "zwj" => "\u200D",
            "zwnj" => "\u200C",
            "ltrmark" => "\u200E",
            "rtlmark" => "\u200F",
            "zwbo" => "\u200B",
            "zwnbo" => "\u2060",
            _ => null
        };
}
