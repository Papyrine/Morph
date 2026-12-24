namespace Morph;

partial class RtfImport
{
    // The numbers of the lists that no table has, which older writers say in the paragraphs themselves (\pn). A
    // \ls is under it: Word's own go to 32767.
    const int oldLists = 100_000;

    const int maxLevels = 9;

    readonly Dictionary<int, RtfList> lists = [];
    readonly Dictionary<int, RtfNumbering> numberings = [];
    readonly List<RtfLevel> ownLists = [];

    // Where each level of each numbering has a paragraph stand
    readonly Dictionary<(int List, int Level), (int Left, int First)> levels = [];

    void ReadLists()
    {
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            if (reader.Token == RtfToken.Open)
            {
                ReadList();
            }
        }
    }

    void ReadList()
    {
        var id = 0;
        var isSimple = false;
        List<RtfLevel> found = [];
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.Read();
                    if (reader is {Token: RtfToken.Word, Word: "listlevel"} &&
                        found.Count < maxLevels)
                    {
                        found.Add(ReadLevel());
                    }
                    else
                    {
                        LeaveGroup();
                    }

                    break;
                case RtfToken.Word when reader.Word == "listid":
                    id = Number;
                    break;
                case RtfToken.Word when reader.Word == "listsimple":
                    isSimple = IsOn;
                    break;
            }
        }

        if (found.Count > 0)
        {
            lists.TryAdd(id, new(id, isSimple, found));
        }
    }

    // The rest of a group whose first token has been read, which may be all there is of it
    void LeaveGroup()
    {
        switch (reader.Token)
        {
            case RtfToken.Close or RtfToken.End:
                break;
            case RtfToken.Open:
                reader.SkipGroup();
                reader.SkipGroup();
                break;
            default:
                reader.SkipGroup();
                break;
        }
    }

    RtfLevel ReadLevel()
    {
        var outside = state;
        state = new(Plain, PlainParagraph);
        var level = new RtfLevel();
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.Read();
                    if (reader is {Token: RtfToken.Word, Word: "leveltext"})
                    {
                        level = level with {Text = LevelText(ReadText(state.TextFont, false))};
                    }
                    else
                    {
                        LeaveGroup();
                    }

                    break;
                case RtfToken.Word:
                    level = reader.Word switch
                    {
                        "levelnfc" or "levelnfcn" => level with {Format = Number},
                        "leveljc" or "leveljcn" => level with {Justification = Number},
                        "levelfollow" => level with {Follow = Number},
                        "levelstartat" => level with {Start = Math.Clamp(Number, 0, 32767)},
                        "levelnorestart" => level with {NoRestart = IsOn},
                        "levellegal" => level with {Legal = IsOn},
                        "s" => level with {Style = Number},
                        _ => level
                    };
                    if (reader.Word != "s")
                    {
                        Format();
                    }

                    break;
            }
        }

        // The bytes of a bullet are of the font the level names after them
        level = level with
        {
            Text = InFont(level.Text, state.Character.Font),
            Character = state.Character,
            Paragraph = state.Paragraph
        };
        state = outside;
        return level;
    }

    // A level's text says how long it is, and has each number as a letter of the level's own code from 0
    static string LevelText(string text)
    {
        if (text.Length == 0)
        {
            return "";
        }

        var written = new StringBuilder();
        foreach (var letter in text.AsSpan(1, Math.Min(text[0], text.Length - 1)))
        {
            if (letter < maxLevels)
            {
                written.Append('%').Append(letter + 1);
            }
            else
            {
                written.Append(letter);
            }
        }

        return written.ToString();
    }

    string InFont(string text, int font) =>
        look.FontOf(font).Charset == symbols
            ? string.Create(
                text.Length,
                text,
                (letters, source) =>
                {
                    for (var i = 0; i < letters.Length; i++)
                    {
                        letters[i] = source[i] is >= ' ' and <= (char) 0xFF ? (char) (0xF000 + source[i]) : source[i];
                    }
                })
            : text;

    void ReadNumberings()
    {
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            if (reader.Token == RtfToken.Open)
            {
                ReadNumbering();
            }
        }
    }

    void ReadNumbering()
    {
        var number = 0;
        var numbering = new RtfNumbering(0);
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.Read();
                    if (reader is {Token: RtfToken.Word, Word: "lfolevel"} &&
                        numbering.Levels.Count < maxLevels)
                    {
                        numbering.Levels.Add(numbering.Levels.Count, ReadOwnLevel());
                    }
                    else
                    {
                        LeaveGroup();
                    }

                    break;
                case RtfToken.Word when reader.Word == "listid":
                    numbering = numbering with {List = Number};
                    break;
                case RtfToken.Word when reader.Word == "ls":
                    number = Number;
                    break;
            }
        }

        if (number is <= 0 or >= oldLists ||
            !lists.TryGetValue(numbering.List, out var list) ||
            !numberings.TryAdd(number, numbering))
        {
            return;
        }

        for (var i = 0; i < list.Levels.Count; i++)
        {
            var level = numbering.Levels.GetValueOrDefault(i).Level ?? list.Levels[i];
            if (level.Paragraph is { } paragraph)
            {
                levels.Add((number, i), (paragraph.Left, paragraph.First));
            }
        }
    }

    (int? Start, RtfLevel? Level) ReadOwnLevel()
    {
        int? start = null;
        RtfLevel? level = null;
        var starts = false;
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.Read();
                    if (reader is {Token: RtfToken.Word, Word: "listlevel"})
                    {
                        level = ReadLevel();
                    }
                    else
                    {
                        LeaveGroup();
                    }

                    break;
                case RtfToken.Word when reader.Word == "listoverridestartat":
                    starts = true;
                    break;
                case RtfToken.Word when reader.Word == "levelstartat":
                    start = Math.Clamp(Number, 0, 32767);
                    break;
            }
        }

        return (starts ? start ?? level?.Start : null, level);
    }

    // The list of a \pn: its number. One said again by the paragraph after goes on with it.
    int ReadOldList()
    {
        var outside = state;
        state = new(Plain, PlainParagraph);
        var level = new RtfLevel();
        var (before, after) = ("", "");
        int? named = null;
        var continues = false;
        while (reader.Read() &&
               reader.Token != RtfToken.Close)
        {
            switch (reader.Token)
            {
                case RtfToken.Open:
                    reader.Read();
                    switch (reader)
                    {
                        case {Token: RtfToken.Word, Word: "pntxtb"}:
                            before = ReadText(state.TextFont, false);
                            break;
                        case {Token: RtfToken.Word, Word: "pntxta"}:
                            after = ReadText(state.TextFont, false);
                            break;
                        default:
                            LeaveGroup();
                            break;
                    }

                    break;
                case RtfToken.Word when reader.Word == "ls":
                    named = Number;
                    break;
                case RtfToken.Word when reader.Word == "pnlvlcont":
                    continues = true;
                    break;
                case RtfToken.Word:
                    level = ReadOldLevel(level);
                    break;
            }
        }

        var character = state.Character;
        state = outside;
        if (named is > 0 and < oldLists)
        {
            return named.Value;
        }

        if (continues)
        {
            return 0;
        }

        level = level with
        {
            Text = InFont(level.Format == bullets ? before + after : $"{before}%1{after}", character.Font),
            Character = character
        };
        var last = story.LastList - oldLists;
        if (last >= 0 &&
            ownLists[last] == level)
        {
            return story.LastList;
        }

        ownLists.Add(level);
        return oldLists + ownLists.Count - 1;
    }

    const int bullets = 23;

    RtfLevel ReadOldLevel(RtfLevel level)
    {
        var character = state.Character;
        switch (reader.Word)
        {
            case "pnlvlblt":
                return level with {Format = bullets};
            case "pndec":
                return level with {Format = 0};
            case "pnucrm":
                return level with {Format = 1};
            case "pnlcrm":
                return level with {Format = 2};
            case "pnucltr":
                return level with {Format = 3};
            case "pnlcltr":
                return level with {Format = 4};
            case "pnord":
                return level with {Format = 5};
            case "pncard":
                return level with {Format = 6};
            case "pnordt":
                return level with {Format = 7};
            case "pnstart":
                return level with {Start = Math.Clamp(Number, 0, 32767)};
            case "pnqc":
                return level with {Justification = 1};
            case "pnqr":
                return level with {Justification = 2};
            case "pnf":
                character = character with {Font = Number, HighFont = Number};
                break;
            case "pnfs":
                character = character with {Size = Math.Clamp(reader.Parameter ?? 24, 1, 3276)};
                break;
            case "pnb":
                character = character with {Bold = IsOn};
                break;
            case "pni":
                character = character with {Italic = IsOn};
                break;
            case "pncf":
                character = character with {Color = Number};
                break;
        }

        state = state with
        {
            Character = character
        };
        return level;
    }

    void WriteLists()
    {
        var markup = draft.Numbering.Markup;
        var ids = new Dictionary<int, int>();
        foreach (var list in lists.Values)
        {
            ids.Add(list.Id, ids.Count);
            markup.Append($"""<w:abstractNum w:abstractNumId="{ids[list.Id]}"><w:nsid w:val="{list.Id:X8}"/><w:multiLevelType w:val="{(list.IsSimple ? "singleLevel" : "multilevel")}"/>""");
            for (var i = 0; i < list.Levels.Count; i++)
            {
                AppendLevel(markup, list.Levels[i], i);
            }

            markup.Append("</w:abstractNum>");
        }

        for (var i = 0; i < ownLists.Count; i++)
        {
            markup.Append($"""<w:abstractNum w:abstractNumId="{lists.Count + i}"><w:multiLevelType w:val="singleLevel"/>""");
            AppendLevel(markup, ownLists[i], 0);
            markup.Append("</w:abstractNum>");
        }

        foreach (var (number, numbering) in numberings)
        {
            markup.Append($"""<w:num w:numId="{number}"><w:abstractNumId w:val="{ids[numbering.List]}"/>""");
            foreach (var (index, (start, level)) in numbering.Levels)
            {
                markup.Append($"""<w:lvlOverride w:ilvl="{index}">""");
                if (start != null)
                {
                    markup.Append($"""<w:startOverride w:val="{start}"/>""");
                }

                if (level != null)
                {
                    AppendLevel(markup, level, index);
                }

                markup.Append("</w:lvlOverride>");
            }

            markup.Append("</w:num>");
        }

        for (var i = 0; i < ownLists.Count; i++)
        {
            markup.Append($"""<w:num w:numId="{oldLists + i}"><w:abstractNumId w:val="{lists.Count + i}"/></w:num>""");
        }
    }

    void AppendLevel(StringBuilder markup, RtfLevel level, int index)
    {
        markup.Append($"""<w:lvl w:ilvl="{index}"><w:start w:val="{level.Start}"/><w:numFmt w:val="{NumberFormatOf(level.Format)}"/>""");
        if (level.NoRestart)
        {
            markup.Append("""<w:lvlRestart w:val="0"/>""");
        }

        if (level.Style is { } style &&
            styles.ContainsKey(style))
        {
            markup.Append($"""<w:pStyle w:val="S{style}"/>""");
        }

        if (level.Legal)
        {
            markup.Append("<w:isLgl/>");
        }

        markup.Append($"""<w:suff w:val="{level.Follow switch { 1 => "space", 2 => "nothing", _ => "tab" }}"/><w:lvlText w:val="{MarkupText.Escape(level.Text)}"/><w:lvlJc w:val="{level.Justification switch { 1 => "center", 2 => "right", _ => "left" }}"/>""");
        if (level.Paragraph is { } paragraph)
        {
            markup.Append("<w:pPr>");
            look.AppendParagraph(markup, paragraph, PlainParagraph);
            markup.Append("</w:pPr>");
        }

        markup.Append("<w:rPr>");
        look.AppendCharacter(markup, level.Character, Plain);
        markup.Append("</w:rPr></w:lvl>");
    }

    static string NumberFormatOf(int format) =>
        format switch
        {
            1 => "upperRoman",
            2 => "lowerRoman",
            3 => "upperLetter",
            4 => "lowerLetter",
            5 => "ordinal",
            6 => "cardinalText",
            7 => "ordinalText",
            10 => "ideographDigital",
            11 => "japaneseCounting",
            12 => "aiueo",
            13 => "iroha",
            14 => "decimalFullWidth",
            16 => "japaneseLegal",
            18 => "decimalEnclosedCircle",
            20 => "aiueoFullWidth",
            21 => "irohaFullWidth",
            22 => "decimalZero",
            bullets => "bullet",
            24 => "ganada",
            25 => "chosung",
            30 => "ideographTraditional",
            31 => "ideographZodiac",
            45 => "hebrew1",
            46 => "arabicAlpha",
            47 => "hebrew2",
            48 => "arabicAbjad",
            58 => "russianLower",
            59 => "russianUpper",
            255 => "none",
            _ => "decimal"
        };
}
