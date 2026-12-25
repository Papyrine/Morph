/// <summary>
/// What REGEXREPLACE puts in the place of a match, as PCRE2 reads it with all it has: <c>$1</c>, <c>${name}</c>,
/// <c>$&amp;</c>, <c>\1</c>, <c>${1:-none}</c> and <c>${1:+found:none}</c>, <c>\U</c>, <c>\L</c> and <c>\E</c> for what
/// follows and <c>\u</c> and <c>\l</c> for the next letter, <c>\n</c> and <c>\x41</c>. It is read once for each match,
/// and what is wrong in it is so only where there is one: <c>REGEXREPLACE("abc","\d","$")</c> is abc.
/// </summary>
sealed class PerlReplacement(string template, PerlPattern pattern, string text, StringBuilder output)
{
    enum Case
    {
        AsIs,
        Upper,
        Lower
    }

    Match match = Match.Empty;
    PerlMatch found;
    Case all;
    Case next;

    /// <summary>Writes what goes in the place of a match, and says whether it could be read.</summary>
    public bool Write(PerlMatch place)
    {
        found = place;
        match = place.Match;
        all = Case.AsIs;
        next = Case.AsIs;
        return Write(0, template.Length);
    }

    void Put(CharSpan written)
    {
        foreach (var ch in written)
        {
            var asked = next == Case.AsIs ? all : next;
            next = Case.AsIs;
            output.Append(asked switch
            {
                Case.Upper => char.ToUpperInvariant(ch),
                Case.Lower => char.ToLowerInvariant(ch),
                _ => ch
            });
        }
    }

    bool Write(int position, int end)
    {
        while (position < end)
        {
            var ch = template[position++];
            if (ch == '$')
            {
                if (!Named(ref position, end))
                {
                    return false;
                }
            }
            else if (ch == '\\')
            {
                if (!Escaped(ref position, end))
                {
                    return false;
                }
            }
            else
            {
                Put([ch]);
            }
        }

        return true;
    }

    bool Escaped(ref int position, int end)
    {
        if (position == end)
        {
            return false;
        }

        var ch = template[position];
        switch (ch)
        {
            case 'U' or 'L':
                all = ch == 'U' ? Case.Upper : Case.Lower;
                position++;
                return true;
            case 'E':
                all = next = Case.AsIs;
                position++;
                return true;
            case 'u' or 'l':
                all = Case.AsIs;
                next = ch == 'u' ? Case.Upper : Case.Lower;
                position++;
                return true;
            case 'Q':
                var close = template.IndexOf(@"\E", position, end - position, StringComparison.Ordinal);
                Put(template.AsSpan((position + 1)..(close < 0 ? end : close)));
                position = close < 0 ? end : close + 2;
                return true;
            case '0':
                return false;
            case >= '1' and <= '9':
                return Group(Digits(ref position, end)) is { } numbered && Put(numbered);
            case 'g' when position + 1 < end && template[position + 1] == '<':
                position += 2;
                var name = Word(ref position, end);
                return position < end &&
                       template[position++] == '>' &&
                       Group(name) is { } called &&
                       Put(called);
            case 'b':
                Put("\b");
                position++;
                return true;
            case 'v':
                Put("\v");
                position++;
                return true;
        }

        if (PerlPattern.Character(template, ref position) is not { } point ||
            position > end)
        {
            return false;
        }

        Put(char.ConvertFromUtf32(point));
        return true;
    }

    // What comes after a $.
    bool Named(ref int position, int end)
    {
        if (position == end)
        {
            return false;
        }

        var ch = template[position];
        switch (ch)
        {
            case '$':
                Put("$");
                break;
            case '&':
                Put(text.AsSpan(found.From..found.To));
                break;
            case '`':
                Put(text.AsSpan(0, found.From));
                break;
            case '\'':
                Put(text.AsSpan(found.To));
                break;
            case '_' when position + 1 == end || !PerlPattern.IsWord(template[position + 1]):
                Put(text);
                break;
            case '*':
                // The mark of a (*MARK), of which there is none.
                position++;
                return Word(ref position, end) == "MARK";
            case '{':
                return Braced(ref position, end);
            case >= '0' and <= '9':
                return Group(Digits(ref position, end)) is { } numbered && Put(numbered);
            default:
                return Group(Word(ref position, end)) is { } called && Put(called);
        }

        position++;
        return true;
    }

    // ${1}, ${name:-otherwise}, ${1:+found:otherwise}.
    bool Braced(ref int position, int end)
    {
        position++;
        if (position < end &&
            template[position] == '*')
        {
            position++;
            return Word(ref position, end) == "MARK" && position < end && template[position++] == '}';
        }

        var name = Word(ref position, end);
        if (Group(name) is not { } group ||
            position == end)
        {
            return false;
        }

        if (template[position] == '}')
        {
            position++;
            return Put(group);
        }

        if (position + 1 >= end ||
            template[position] != ':' ||
            template[position + 1] is not ('-' or '+'))
        {
            return false;
        }

        var isEither = template[position + 1] == '+';
        var first = position + 2;
        var second = End(first, end, isEither);
        if (second == end)
        {
            return false;
        }

        var hasSecond = template[second] == ':';
        var close = hasSecond ? End(second + 1, end, false) : second;
        if (close == end)
        {
            return false;
        }

        position = close + 1;
        if (isEither)
        {
            return group.Success ? Write(first, second) : !hasSecond || Write(second + 1, close);
        }

        return group.Success ? Put(group) : Write(first, second);
    }

    // Where what is said of a group ends: at its brace, or at a colon that parts the two.
    int End(int position, int end, bool partsAtColon)
    {
        var within = 0;
        for (; position < end; position++)
        {
            switch (template[position])
            {
                case '\\':
                    position++;
                    break;
                case '$' when position + 1 < end && template[position + 1] == '{':
                    within++;
                    position++;
                    break;
                case '}' when within > 0:
                    within--;
                    break;
                case '}':
                case ':' when partsAtColon && within == 0:
                    return position;
            }
        }

        return end;
    }

    string Digits(ref int position, int end)
    {
        var from = position;
        while (position < end &&
               char.IsAsciiDigit(template[position]))
        {
            position++;
        }

        return template[from..position];
    }

    string Word(ref int position, int end)
    {
        var from = position;
        while (position < end &&
               PerlPattern.IsWord(template[position]))
        {
            position++;
        }

        return template[from..position];
    }

    // A group by its number or its name, or null where the pattern has none.
    Group? Group(string name)
    {
        if (!int.TryParse(name, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
        {
            number = pattern.Group(name);
        }

        return number < 0 || number > pattern.Groups ? null : match.Groups[number];
    }

    // The whole of a match is what is left of it after a \K; a group that found nothing is nothing.
    bool Put(Group group)
    {
        Put(ReferenceEquals(group, match) ? text.AsSpan(found.From..found.To) : group.ValueSpan);
        return true;
    }
}
