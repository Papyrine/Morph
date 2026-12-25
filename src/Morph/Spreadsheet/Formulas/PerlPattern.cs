/// <summary>
/// A regular expression the way REGEXTEST, REGEXEXTRACT and REGEXREPLACE read one, which is PCRE2's, turned into one
/// .NET reads. The two part in small things: PCRE2 numbers the named groups with the others, has possessive
/// quantifiers, <c>[[:alpha:]]</c>, <c>\h</c>, <c>\R</c>, <c>\Q…\E</c> and <c>\K</c>, takes a character past U+FFFF
/// as one, ends a line at a carriage return too, and refuses what .NET lets pass, <c>\u0041</c> say. What each comes
/// to was asked of Excel over COM (FunctionAnswersTests).
///
/// Of what .NET has nothing for — recursion, scripts such as <c>\p{Greek}</c>, <c>(?|</c>, classes within classes,
/// <c>(*SKIP)</c> — nothing is guessed: the pattern is <see cref="IsUnknown"/>, and a formula that has it keeps the
/// value Excel gave it.
/// </summary>
sealed class PerlPattern
{
    // Two that make one character, and any that is one by itself.
    const string pair = @"[\uD800-\uDBFF][\uDC00-\uDFFF]";
    const string halves = @"\uD800-\uDFFF";

    const string blank = @"\t \u00A0\u1680\u180E\u2000-\u200A\u202F\u205F\u3000";
    const string notBlank = @"\u0000-\u0008\u000A-\u001F\u0021-\u009F\u00A1-\u167F\u1681-\u180D\u180F-\u1FFF\u200B-\u202E\u2030-\u205E\u2060-\u2FFF\u3001-\uFFFF";
    const string lineEnd = @"\n\u000B\f\r\u0085\u2028\u2029";
    const string notLineEnd = @"\u0000-\u0009\u000E-\u0084\u0086-\u2027\u202A-\uFFFF";
    const string word = @"\w\p{N}";
    const string notWord = @"\p{Mc}\p{Me}\p{Pd}\p{Ps}\p{Pe}\p{Pi}\p{Pf}\p{Po}\p{S}\p{Z}\p{C}";

    // Where a match is taken to start, for \K.
    const string start = "from";

    // The least and the most of a quantifier.
    const int most = 65_535;

    static readonly TimeSpan longest = TimeSpan.FromSeconds(1);

    static readonly HashSet<string> categories = [with(StringComparer.OrdinalIgnoreCase),
        "L", "Ll", "Lu", "Lt", "Lm", "Lo", "M", "Mn", "Mc", "Me", "N", "Nd", "Nl", "No",
        "P", "Pc", "Pd", "Ps", "Pe", "Pi", "Pf", "Po", "S", "Sm", "Sc", "Sk", "So", "Z", "Zs", "Zl", "Zp",
        "C", "Cc", "Cf", "Cs", "Co", "Cn"
    ];

    // What a class has by name, and what it has by the name after ^, null where there is no short way to say it.
    static readonly Dictionary<string, (string Has, string? HasNot)> named = new()
    {
        ["alpha"] = (@"\p{L}", @"\P{L}"),
        ["lower"] = (@"\p{Ll}", @"\P{Ll}"),
        ["upper"] = (@"\p{Lu}", @"\P{Lu}"),
        ["digit"] = (@"\d", @"\D"),
        ["alnum"] = (@"\p{L}\p{N}", @"\p{M}\p{P}\p{S}\p{Z}\p{C}"),
        ["space"] = (@"\s", @"\S"),
        ["blank"] = (blank, notBlank),
        ["word"] = (word, notWord),
        ["punct"] = (@"\p{P}$+<=>\^`|~", null),
        ["cntrl"] = (@"\p{Cc}", @"\P{Cc}"),
        ["ascii"] = (@"\u0000-\u007F", @"\u0080-\uFFFF"),
        ["xdigit"] = ("0-9A-Fa-f", @"\u0000-/:-@G-`g-\uFFFF"),
        ["graph"] = (@"\p{L}\p{M}\p{N}\p{P}\p{S}\p{Cf}", null),
        ["print"] = (@"\p{L}\p{M}\p{N}\p{P}\p{S}\p{Cf}\p{Zs}", null)
    };

    // Letters that are the same but for case and that .NET takes for others.
    static readonly string[] alike = ["sS\u017F", "\u03C3\u03A3\u03C2", "\u00B5\u03BC\u039C", "\u00DF\u1E9E", "\u03B8\u0398\u03D1\u03F4"];

    readonly record struct Settings(bool IgnoreCase, bool Multiline, bool DotAll, bool Extended, bool NamedOnly);

    readonly record struct Open(int Start, Settings Settings, bool IsBehind);

    readonly string text;
    readonly bool hasPairs;
    readonly StringBuilder output = new();
    readonly Stack<Open> opened = new();
    readonly Dictionary<string, int> names = new(StringComparer.Ordinal);

    Settings settings;
    int position;
    int groups;
    int furthest;
    bool isBehind;

    // Where what a quantifier goes for begins in what was written, -1 where there is nothing for one.
    int last = -1;

    Regex? expression;

    PerlPattern(string text, bool ignoreCase, bool hasPairs)
    {
        this.text = text;
        this.hasPairs = hasPairs || text.Any(char.IsSurrogate);
        settings = new(ignoreCase, false, false, false, false);
        try
        {
            Read();
            var options = RegexOptions.CultureInvariant | (ignoreCase ? RegexOptions.IgnoreCase : RegexOptions.None);
            expression = new(output.ToString(), options, longest);
        }
        catch (PerlPatternException exception)
        {
            IsUnknown = exception.IsUnknown;
        }
        catch (ArgumentException)
        {
            // One that neither reads: a group asked for that is not there.
        }
    }

    /// <summary>Reads a pattern, for texts that have characters past U+FFFF in them or for those that do not.</summary>
    public static PerlPattern Read(string text, bool ignoreCase, bool hasPairs) =>
        new(text, ignoreCase, hasPairs);

    /// <summary>Whether it is one Excel refuses.</summary>
    public bool IsWrong => expression == null && !IsUnknown;

    /// <summary>Whether it has what .NET has nothing for, or took so long that Excel may have given up on it.</summary>
    public bool IsUnknown { get; private set; }

    /// <summary>How many groups it has.</summary>
    public int Groups => groups;

    /// <summary>A group's number by its name, -1 where there is none.</summary>
    public int Group(string name) =>
        names.GetValueOrDefault(name, -1);

    /// <summary>
    /// Where it is found in a text, all of them or the first, and null where looking took too long: a pattern such as
    /// <c>(a+)+$</c> takes for ever, and what Excel does then goes by how many steps it has taken.
    /// </summary>
    public List<PerlMatch>? In(string within, bool all)
    {
        var found = new List<PerlMatch>();
        try
        {
            for (var match = expression!.Match(within); match.Success; match = match.NextMatch())
            {
                var from = match.Groups[start];
                found.Add(new(match, from.Success ? from.Index : match.Index, match.Index + match.Length));
                if (!all)
                {
                    break;
                }
            }
        }
        catch (RegexMatchTimeoutException)
        {
            expression = null;
            IsUnknown = true;
            return null;
        }

        return found;
    }

    [DoesNotReturn]
    static void Wrong() => throw new PerlPatternException(false);

    [DoesNotReturn]
    static void Unknown() => throw new PerlPatternException(true);

    bool IsNext(string wanted) =>
        string.CompareOrdinal(text, position, wanted, 0, wanted.Length) == 0;

    bool Skip(string wanted)
    {
        if (!IsNext(wanted))
        {
            return false;
        }

        position += wanted.Length;
        return true;
    }

    char Next()
    {
        if (position == text.Length)
        {
            Wrong();
        }

        return text[position++];
    }

    void Read()
    {
        while (Skip("(*UTF)") ||
               Skip("(*UCP)"))
        {
        }

        while (position < text.Length)
        {
            var ch = text[position++];
            switch (ch)
            {
                case '\\':
                    Escaped();
                    break;
                case '[':
                    Class();
                    break;
                case '(':
                    Group();
                    break;
                case ')':
                    Close();
                    break;
                case '|':
                    output.Append('|');
                    last = -1;
                    break;
                case '.':
                    Atom(settings.DotAll ? @"\s\S" : @"^\r\n", true);
                    break;
                case '^':
                    // Not after the last line's end, which .NET takes for the start of one more.
                    Place(settings.Multiline ? @"(?:\A|(?<=\n|\r(?!\n))(?!\z))" : @"\A");
                    break;
                case '$':
                    Place(settings.Multiline ? @"(?=\r|\n|\z)(?<!\r(?=\n))" : @"(?=\r?\n?\z)");
                    break;
                case '*' or '+' or '?':
                    Quantifier(ch.ToString(), ch != '?');
                    break;
                case '{' when Counted() is { } counted:
                    Quantifier(counted.Text, counted.IsEndless);
                    break;
                case ' ' or '\t' or '\n' or '\r' or '\f' or '\v' when settings.Extended:
                    break;
                case '#' when settings.Extended:
                    var end = text.AsSpan(position).IndexOfAny('\r', '\n');
                    position = end < 0 ? text.Length : position + end;
                    break;
                default:
                    position--;
                    Literal(Point());
                    break;
            }
        }

        if (opened.Count > 0 ||
            furthest > groups)
        {
            Wrong();
        }
    }

    // The character there, two halves being one.
    int Point()
    {
        if (!Rune.TryGetRuneAt(text, position, out var rune))
        {
            Wrong();
        }

        position += rune.Utf16SequenceLength;
        return rune.Value;
    }

    static string Written(int point) =>
        string.Concat(char.ConvertFromUtf32(point).Select(_ => $"\\u{(int) _:X4}"));

    // The character, and those .NET does not know for the same where case does not count.
    string Alike(int point) =>
        settings.IgnoreCase &&
        point <= char.MaxValue &&
        alike.FirstOrDefault(_ => _.Contains((char) point)) is { } all
            ? string.Concat(all.Select(_ => Written(_)))
            : Written(point);

    void Literal(int point)
    {
        last = output.Length;
        if (Alike(point) is { Length: > 12 } all)
        {
            output.Append('[').Append(all).Append(']');
            return;
        }

        output.Append(point > char.MaxValue ? $"(?:{Written(point)})" :
            char.IsAsciiLetterOrDigit((char) point) ? ((char) point).ToString() :
            Written(point));
    }

    // One of a class's characters. Where there are characters of two halves, one that is not among those named is one
    // too, and half of one is none.
    void Atom(string set, bool takesOthers)
    {
        last = output.Length;
        if (!hasPairs)
        {
            output.Append('[').Append(set).Append(']');
            return;
        }

        if (!takesOthers)
        {
            output.Append($"[{set}-[{halves}]]");
            return;
        }

        output.Append(set[0] == '^' ? $"(?:{pair}|[{set}{halves}])" : $"(?:{pair}|[{set}-[{halves}]])");
    }

    // Somewhere rather than something, which no quantifier goes with.
    void Place(string written)
    {
        output.Append(written);
        last = -1;
    }

    // What there is in braces, or null where they are no quantifier: a{ is an a and a brace.
    (string Text, bool IsEndless)? Counted()
    {
        var end = text.IndexOf('}', position);
        if (end < 0)
        {
            return null;
        }

        var parts = text[position..end].Split(',');
        if (parts.Length > 2 ||
            parts.All(string.IsNullOrWhiteSpace))
        {
            return null;
        }

        var numbers = new int[parts.Length];
        for (var index = 0; index < parts.Length; index++)
        {
            var part = parts[index].Trim(' ', '\t');
            if (part.AsSpan().ContainsAnyExceptInRange('0', '9'))
            {
                return null;
            }

            numbers[index] = part.Length == 0 ? index == 0 ? 0 : int.MaxValue : part.Length > 6 ? most + 1 : int.Parse(part, CultureInfo.InvariantCulture);
        }

        var isEndless = numbers[^1] == int.MaxValue;
        if (numbers[0] > most ||
            (numbers[^1] > most && !isEndless) ||
            numbers[^1] < numbers[0])
        {
            Wrong();
        }

        position = end + 1;
        return (
            parts.Length == 1 ? $"{{{numbers[0]}}}" : isEndless ? $"{{{numbers[0]},}}" : $"{{{numbers[0]},{numbers[1]}}}",
            isEndless);
    }

    void Quantifier(string written, bool isEndless)
    {
        // What stands before something is of so many characters at the most.
        if (last < 0 ||
            (isEndless && isBehind))
        {
            Wrong();
        }

        output.Append(written);
        if (Skip("+"))
        {
            output.Insert(last, "(?>").Append(')');
        }
        else if (Skip("?"))
        {
            output.Append('?');
        }

        last = -1;
    }

    void Close()
    {
        if (!opened.TryPop(out var open))
        {
            Wrong();
        }

        output.Append(')');
        last = open.Start;
        settings = open.Settings;
        isBehind = open.IsBehind;
    }

    void Begin(string written)
    {
        opened.Push(new(output.Length, settings, isBehind));
        output.Append(written);
        last = -1;
    }

    void Capture(string? name)
    {
        groups++;
        if (name != null &&
            !names.TryAdd(name, groups))
        {
            Wrong();
        }

        Begin($"(?<{groups}>");
    }

    // A group's name, up to what closes it.
    string Name(char closing)
    {
        var end = text.IndexOf(closing, position);
        if (end < 0)
        {
            Wrong();
        }

        var name = text[position..end];
        if (!IsName(name))
        {
            Wrong();
        }

        position = end + 1;
        return name;
    }

    static bool IsName(string name) =>
        name.Length is > 0 and <= 128 &&
        !char.IsDigit(name[0]) &&
        name.All(IsWord);

    /// <summary>Whether a character can be in the name of a group.</summary>
    public static bool IsWord(char ch) =>
        ch == '_' || char.IsLetter(ch) || char.IsDigit(ch);

    void Group()
    {
        if (IsNext("*"))
        {
            // (*SKIP) and the like, and the names that lookarounds have.
            if (position + 1 < text.Length &&
                char.IsAsciiLetter(text[position + 1]))
            {
                Unknown();
            }

            Wrong();
        }

        if (!Skip("?"))
        {
            if (settings.NamedOnly)
            {
                Begin("(?:");
                return;
            }

            Capture(null);
            return;
        }

        foreach (var kind in (ReadOnlySpan<string>) [":", "=", "!", ">", "<=", "<!"])
        {
            if (Skip(kind))
            {
                Begin($"(?{kind}");
                isBehind |= kind[0] == '<';
                return;
            }
        }

        var ch = Next();
        switch (ch)
        {
            case '#':
                var end = text.IndexOf(')', position);
                if (end < 0)
                {
                    Wrong();
                }

                position = end + 1;
                break;
            case '<':
                if (IsNext("*"))
                {
                    Unknown();
                }

                Capture(Name('>'));
                break;
            case '\'':
                Capture(Name('\''));
                break;
            case 'P':
                if (Skip("<"))
                {
                    Capture(Name('>'));
                }
                else if (Skip("="))
                {
                    Again(Name(')'));
                }
                else if (IsNext(">"))
                {
                    Unknown();
                }
                else
                {
                    Wrong();
                }

                break;
            case '(':
                Condition();
                break;
            case '|' or 'R' or '&' or '+' or 'C' or '*' or >= '0' and <= '9':
                Unknown();
                break;
            default:
                position--;
                Options();
                break;
        }
    }

    // (?(1)a|b) goes by whether a group was found, and (?(?=a)a|b) by what comes next.
    void Condition()
    {
        if (IsNext("?"))
        {
            position--;
            Begin("(?");
            return;
        }

        var closing = Skip("<") ? '>' : Skip("'") ? '\'' : ')';
        var end = text.IndexOf(closing, position);
        if (end < 0)
        {
            Wrong();
        }

        var name = text[position..end];
        position = end + 1;
        if (closing != ')' &&
            !Skip(")"))
        {
            Wrong();
        }

        if (names.TryGetValue(name, out var number))
        {
        }
        else if (!int.TryParse(name, NumberStyles.None, CultureInfo.InvariantCulture, out number))
        {
            Unknown();
        }

        furthest = Math.Max(furthest, number);
        Begin($"(?({number})");
    }

    // (?i) for what is left of the group, (?i:…) for a group of its own.
    void Options()
    {
        var now = settings;
        var isOn = true;
        if (Skip("^"))
        {
            now = default;
        }

        while (true)
        {
            var ch = Next();
            switch (ch)
            {
                case '-' when isOn:
                    isOn = false;
                    if (position < text.Length &&
                        char.IsAsciiDigit(text[position]))
                    {
                        Unknown();
                    }

                    break;
                case 'i':
                    now = now with {IgnoreCase = isOn};
                    break;
                case 'm':
                    now = now with {Multiline = isOn};
                    break;
                case 's':
                    now = now with {DotAll = isOn};
                    break;
                case 'x' when !IsNext("x"):
                    now = now with {Extended = isOn};
                    break;
                case 'n':
                    now = now with {NamedOnly = isOn};
                    break;
                case 'x' or 'J' or 'U' or 'a' or 'r':
                    Unknown();
                    break;
                case ')' or ':':
                    var written = now.IgnoreCase == settings.IgnoreCase ? "" : now.IgnoreCase ? "i" : "-i";
                    if (ch == ':')
                    {
                        Begin($"(?{written}:");
                    }
                    else
                    {
                        Place(written.Length == 0 ? "" : $"(?{written})");
                    }

                    settings = now;
                    return;
                default:
                    Wrong();
                    break;
            }
        }
    }

    // What a group found, once more.
    void Again(int number)
    {
        if (number < 1)
        {
            Wrong();
        }

        furthest = Math.Max(furthest, number);
        last = output.Length;
        output.Append($@"(?:\{number})");
    }

    void Again(string name)
    {
        // It can be one that comes later.
        if (!names.TryGetValue(name, out var number))
        {
            Unknown();
        }

        Again(number);
    }

    void Escaped()
    {
        var ch = Next();
        switch (ch)
        {
            case 'd':
                Atom(@"\d", false);
                break;
            case 'w':
                Atom(word, false);
                break;
            case 's':
                Atom(@"\s", false);
                break;
            case 'h':
                Atom(blank, false);
                break;
            case 'v':
                Atom(lineEnd, false);
                break;
            case 'D':
                Atom(@"^\d", true);
                break;
            case 'W':
                Atom("^" + word, true);
                break;
            case 'S':
                Atom(@"^\s", true);
                break;
            case 'H':
                Atom("^" + blank, true);
                break;
            case 'V':
                Atom("^" + lineEnd, true);
                break;
            case 'N':
                Atom(@"^\r\n", true);
                break;
            case 'p' or 'P':
                Atom(Property(ch == 'P'), false);
                break;
            case 'R':
                last = output.Length;
                output.Append($@"(?>\r\n|[{lineEnd}])");
                break;
            case 'X':
                // A letter and the marks on it; what emoji are put together of is more than that.
                if (hasPairs)
                {
                    Unknown();
                }

                last = output.Length;
                output.Append(@"(?>\r\n|\P{M}\p{M}*|\p{M}+)");
                break;
            case 'K':
                Place($"(?<{start}>)");
                break;
            case 'A' or 'z' or 'G' or 'b' or 'B':
                Place($"\\{ch}");
                break;
            case 'Z':
                Place(@"(?=\r?\n?\z)");
                break;
            case 'Q':
                var end = text.IndexOf(@"\E", position, StringComparison.Ordinal);
                end = end < 0 ? text.Length : end;
                while (position < end)
                {
                    Literal(Point());
                }

                break;
            case 'E':
                break;
            case 'g':
                Referred();
                break;
            case 'k':
                Again(Name(Next() switch
                {
                    '<' => '>',
                    '\'' => '\'',
                    '{' => '}',
                    _ => '\0'
                }));
                break;
            case >= '1' and <= '9':
                Numbered();
                break;
            default:
                position--;
                Literal(Character());
                break;
        }
    }

    // \1 to \9 are groups, and so is a longer number there are as many groups for; any other is a character's in octal.
    void Numbered()
    {
        var from = position - 1;
        while (position < text.Length &&
               char.IsAsciiDigit(text[position]))
        {
            position++;
        }

        if (int.TryParse(text.AsSpan(from, position - from), NumberStyles.None, CultureInfo.InvariantCulture, out var number) &&
            (number < 10 || number <= groups))
        {
            Again(number);
            return;
        }

        position = from;
        if (text[from] >= '8')
        {
            Wrong();
        }

        Literal(Octal(3));
    }

    // \g1, \g{-1}, \g{name}; \g<1> goes through the group's pattern again.
    void Referred()
    {
        if (IsNext("<") ||
            IsNext("'"))
        {
            Unknown();
        }

        string name;
        if (Skip("{"))
        {
            var end = text.IndexOf('}', position);
            if (end < 0)
            {
                Wrong();
            }

            name = text[position..end].Trim(' ', '\t');
            position = end + 1;
        }
        else
        {
            var from = position;
            _ = Skip("-") || Skip("+");
            while (position < text.Length &&
                   char.IsAsciiDigit(text[position]))
            {
                position++;
            }

            name = text[from..position];
        }

        if (!int.TryParse(name, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number))
        {
            if (!IsName(name))
            {
                Wrong();
            }

            Again(name);
            return;
        }

        Again(name[0] == '-' ? groups + 1 + number : name[0] == '+' ? groups + number : number);
    }

    int Octal(int digits)
    {
        var value = 0;
        for (var count = 0; count < digits && position < text.Length && text[position] is >= '0' and <= '7'; count++)
        {
            value = value * 8 + text[position++] - '0';
        }

        return value;
    }

    // A character by its number in braces.
    static int? Braced(string text, ref int position, int radix)
    {
        var end = text.IndexOf('}', position);
        if (position >= text.Length ||
            text[position] != '{' ||
            end < 0)
        {
            return null;
        }

        var digits = text[(position + 1)..end].Trim(' ', '\t');
        if (digits.Length is 0 or > 8 ||
            digits.Any(_ => !char.IsAsciiHexDigit(_) || (radix == 8 && _ is not (>= '0' and <= '7'))))
        {
            return null;
        }

        position = end + 1;
        return Convert.ToInt32(digits, radix) is var point && Rune.IsValid(point) ? point : null;
    }

    int Character() =>
        Character(text, ref position) is { } point ? point : throw new PerlPatternException(false);

    /// <summary>
    /// The character that is written after a backslash, in a pattern as in what is put in its place; null where there
    /// is none so written.
    /// </summary>
    public static int? Character(string text, ref int position)
    {
        if (!Rune.TryGetRuneAt(text, position, out var rune))
        {
            return null;
        }

        position += rune.Utf16SequenceLength;
        switch (rune.Value)
        {
            case 'a':
                return 7;
            case 'e':
                return 27;
            case 'f':
                return '\f';
            case 'n':
                return '\n';
            case 'r':
                return '\r';
            case 't':
                return '\t';
            case 'o':
                return Braced(text, ref position, 8);
            case 'c':
                if (position == text.Length ||
                    text[position] is < ' ' or > '~')
                {
                    return null;
                }

                return char.ToUpperInvariant(text[position++]) ^ 64;
            case 'x':
                if (position < text.Length &&
                    text[position] == '{')
                {
                    return Braced(text, ref position, 16);
                }

                var from = position;
                while (position < text.Length &&
                       position < from + 2 &&
                       char.IsAsciiHexDigit(text[position]))
                {
                    position++;
                }

                return position == from ? null : Convert.ToInt32(text[from..position], 16);
            case '0':
                var value = 0;
                for (var count = 0; count < 2 && position < text.Length && text[position] is >= '0' and <= '7'; count++)
                {
                    value = value * 8 + text[position++] - '0';
                }

                return value;
            case var point when point < 128 && char.IsAsciiLetterOrDigit((char) point):
                return null;
            default:
                return rune.Value;
        }
    }

    // \p{Lu}, \p{^Lu}, \pL.
    string Property(bool isNot)
    {
        var name = Next().ToString();
        if (name == "{")
        {
            var end = text.IndexOf('}', position);
            if (end < 0)
            {
                Wrong();
            }

            name = text[position..end].Trim(' ', '\t');
            position = end + 1;
            if (name.StartsWith('^'))
            {
                isNot = !isNot;
                name = name[1..].Trim(' ', '\t');
            }
        }

        // .NET knows no more of a character of two halves than that it is one.
        if (hasPairs)
        {
            Unknown();
        }

        if (name == "L&")
        {
            if (isNot)
            {
                Unknown();
            }

            return @"\p{Lu}\p{Ll}\p{Lt}";
        }

        if (name.Equals("Any", StringComparison.OrdinalIgnoreCase))
        {
            return isNot ? @"^\s\S" : @"\s\S";
        }

        if (!categories.TryGetValue(name, out var known))
        {
            Unknown();
        }

        return isNot ? $"\\P{{{known}}}" : $"\\p{{{known}}}";
    }

    void Class()
    {
        // [:alpha:] is for within one.
        if (position < text.Length &&
            text[position] is ':' or '.' or '=' &&
            text.IndexOf(']', position) is var closing &&
            closing > position + 1 &&
            text[closing - 1] == text[position])
        {
            Wrong();
        }

        var isNot = Skip("^");
        var set = new StringBuilder();
        var pairs = new List<string>();
        var isFirst = true;
        var takesOthers = false;
        while (true)
        {
            var ch = Next();
            if (ch == ']' &&
                !isFirst)
            {
                break;
            }

            isFirst = false;
            if (ch == '[')
            {
                Named(set);
                continue;
            }

            if (ch == '\\' &&
                Skip("Q"))
            {
                var end = text.IndexOf(@"\E", position, StringComparison.Ordinal);
                end = end < 0 ? text.Length : end;
                while (position < end)
                {
                    Add(Point());
                }

                continue;
            }

            if (ch == '\\' &&
                Skip("E"))
            {
                continue;
            }

            // Sets of sets: [a--b], [a&&b].
            if (ch is '-' or '&' or '|' or '~' &&
                set.Length > 0 &&
                position < text.Length &&
                text[position] == ch)
            {
                Unknown();
            }

            int? from;
            if (ch == '\\')
            {
                from = InClass(set, ref takesOthers);
            }
            else
            {
                position--;
                from = Point();
            }

            var isRange = IsNext("-") &&
                          position + 1 < text.Length &&
                          text[position + 1] != ']';
            if (from is not { } first)
            {
                // No range starts at a set.
                if (isRange &&
                    text[position + 1] != '-')
                {
                    Wrong();
                }

                continue;
            }

            if (!isRange)
            {
                Add(first);
                continue;
            }

            position++;
            if (IsNext("-") ||
                IsNext("["))
            {
                Unknown();
            }

            int to;
            if (Skip("\\"))
            {
                var ignored = false;
                to = InClass(new(), ref ignored) ?? throw new PerlPatternException(false);
            }
            else
            {
                to = Point();
            }

            if (to < first)
            {
                Wrong();
            }

            Range(first, to);
        }

        if (isNot)
        {
            if (takesOthers &&
                hasPairs)
            {
                Unknown();
            }

            var written = pairs.Count == 0 ? "" : $"(?!{string.Join('|', pairs)})";
            var from = output.Length;
            output.Append("(?:").Append(written);
            Atom("^" + set, true);
            output.Append(')');
            last = from;
            return;
        }

        if (pairs.Count == 0)
        {
            Atom(set.ToString(), takesOthers);
            return;
        }

        var begun = output.Length;
        output.Append("(?:").AppendJoin('|', pairs);
        if (set.Length > 0)
        {
            output.Append('|');
            Atom(set.ToString(), takesOthers);
        }

        output.Append(')');
        last = begun;
        return;

        void Add(int point)
        {
            if (point > char.MaxValue)
            {
                pairs.Add(Written(point));
                return;
            }

            set.Append(Alike(point));
        }

        void Range(int first, int final)
        {
            if (final <= char.MaxValue)
            {
                set.Append(Written(first)).Append('-').Append(Written(final));
                return;
            }

            var one = char.ConvertFromUtf32(first);
            var other = char.ConvertFromUtf32(final);
            if (one.Length == 1 ||
                one[0] != other[0])
            {
                Unknown();
            }

            pairs.Add($"\\u{(int) one[0]:X4}[\\u{(int) one[1]:X4}-\\u{(int) other[1]:X4}]");
        }
    }

    // What a backslash is before in a class: a character, or several, which are added to it.
    int? InClass(StringBuilder set, ref bool takesOthers)
    {
        var ch = Next();
        var written = ch switch
        {
            'd' => @"\d",
            'w' => word,
            's' => @"\s",
            'h' => blank,
            'v' => lineEnd,
            'D' => @"\D",
            'W' => notWord,
            'S' => @"\S",
            'H' => notBlank,
            'V' => notLineEnd,
            'p' or 'P' => Property(ch == 'P'),
            _ => null
        };
        if (written != null)
        {
            if (written[0] == '^')
            {
                Unknown();
            }

            set.Append(written);
            takesOthers |= char.IsAsciiLetterUpper(ch) && ch != 'P';
            return null;
        }

        if (ch == 'b')
        {
            return '\b';
        }

        if (ch is >= '1' and <= '7')
        {
            position--;
            return Octal(3);
        }

        position--;
        return Character();
    }

    // [:alpha:] in a class; a class within one is another matter.
    void Named(StringBuilder set)
    {
        var end = text.IndexOf(":]", position, StringComparison.Ordinal);
        if (!IsNext(":") ||
            end < 0)
        {
            if (text.AsSpan(position).Count(']') < 2)
            {
                Wrong();
            }

            Unknown();
        }

        var name = text[(position + 1)..end];
        var isNot = name.StartsWith('^');
        if (!named.TryGetValue(isNot ? name[1..] : name, out var known))
        {
            Wrong();
        }

        position = end + 2;
        if (isNot &&
            (known.HasNot == null || hasPairs))
        {
            Unknown();
        }

        set.Append(isNot ? known.HasNot : known.Has);
    }
}
