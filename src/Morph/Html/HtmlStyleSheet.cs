/// <summary>
/// The rules of a page's <c>&lt;style&gt;</c> elements, each selector kept by the element it names that is looked for
/// next, and that by the one thing an element has to have to be it, its id, its first class or its type. So only the
/// rules that could be of an element are ever looked at for it: <c>.report p</c> is found by <c>report</c>, and by
/// <c>p</c> while an element of that class is open (<see cref="HtmlStyles"/>). What Word reads of a sheet was probed on
/// 2026-12-24 (docs/html-import.md, Style sheets).
/// </summary>
sealed class HtmlStyleSheet
{
    readonly Dictionary<string, List<(HtmlSelector Selector, int Position)>> ids = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, List<(HtmlSelector Selector, int Position)>> classes = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, List<(HtmlSelector Selector, int Position)>> types = new(StringComparer.OrdinalIgnoreCase);

    int selectors;

    /// <summary>The rules of a page's style sheets, in their order; null when it has none.</summary>
    public static HtmlStyleSheet? Of(IDocument document)
    {
        HtmlStyleSheet? sheet = null;
        // One in the body is of the whole page too, what stands above it included. One that is linked is never
        // fetched, whether by a <link> or an @import.
        foreach (var element in document.QuerySelectorAll("style"))
        {
            if (IsCss(element.GetAttribute("type")) &&
                IsOfPaper(element.GetAttribute("media")))
            {
                (sheet ??= new()).Read(element.TextContent);
            }
        }

        return sheet?.selectors > 0 ? sheet : null;
    }

    static bool IsCss(string? type) =>
        string.IsNullOrWhiteSpace(type) ||
        type.AsSpan().Trim().Equals("text/css", StringComparison.OrdinalIgnoreCase);

    // Word reads a sheet for the screen as well as one for print. One for a screen of some width is of neither.
    static bool IsOfPaper(string? media)
    {
        if (string.IsNullOrWhiteSpace(media))
        {
            return true;
        }

        foreach (var range in media.AsSpan().Split(','))
        {
            var name = media.AsSpan(range).Trim();
            if (name.Equals("all", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("print", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("screen", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>What names an element of an id, by it.</summary>
    public List<(HtmlSelector Selector, int Position)>? OfId(CharSpan id) =>
        ids.GetAlternateLookup<CharSpan>().TryGetValue(id, out var found) ? found : null;

    /// <summary>What names an element of a class, by it.</summary>
    public List<(HtmlSelector Selector, int Position)>? OfClass(CharSpan name) =>
        classes.GetAlternateLookup<CharSpan>().TryGetValue(name, out var found) ? found : null;

    /// <summary>What names an element of a type by it, and by no class or id.</summary>
    public List<(HtmlSelector Selector, int Position)>? OfType(string type) =>
        types.GetValueOrDefault(type);

    /// <summary>Takes the first class off an element's <c>class</c>, empty once there is none.</summary>
    public static CharSpan TakeClass(ref CharSpan text)
    {
        text = text.TrimStart(" \t\r\n\f");
        var end = text.IndexOfAny(" \t\r\n\f");
        var name = end < 0 ? text : text[..end];
        text = text[name.Length..];
        return name;
    }

    void Read(string text)
    {
        CharSpan rest = WithoutComments(text);
        while (true)
        {
            // Word reads on past a brace that closes nothing.
            rest = rest.TrimStart(" \t\r\n\f;}");
            if (rest.IsEmpty)
            {
                return;
            }

            if (rest[0] == '@')
            {
                SkipAtRule(ref rest);
                continue;
            }

            var names = HtmlDeclarations.Take(ref rest, '{');
            var declarations = HtmlDeclarations.Take(ref rest, '}');
            ReadRule(names, declarations);
        }
    }

    // None says anything of an element in Word, a @media's rules no more than a @page's, whatever it is of: print,
    // the screen and all alike.
    static void SkipAtRule(ref CharSpan text)
    {
        var end = HtmlDeclarations.IndexOf(text, ';', '{');
        if (end < 0)
        {
            text = default;
            return;
        }

        var hasBlock = text[end] == '{';
        text = text[(end + 1)..];
        if (hasBlock)
        {
            HtmlDeclarations.Take(ref text, '}');
        }
    }

    // A rule with a selector in it that is not known is left out whole, the ones that are known with it, in Word as
    // CSS says.
    void ReadRule(CharSpan names, CharSpan declarations)
    {
        var style = HtmlDeclarations.Read(declarations);
        if (ReferenceEquals(style, HtmlStyle.None))
        {
            return;
        }

        var read = new List<HtmlSelector>();
        while (true)
        {
            var end = HtmlDeclarations.IndexOf(names, ',', ',');
            if (!HtmlSelector.TryRead(end < 0 ? names : names[..end], style, selectors + read.Count, out var selector))
            {
                return;
            }

            if (selector != null)
            {
                read.Add(selector);
            }

            if (end < 0)
            {
                break;
            }

            names = names[(end + 1)..];
        }

        selectors += read.Count;
        foreach (var selector in read)
        {
            Kept(selector).Add((selector, 0));
        }
    }

    /// <summary>Notes that an element is open which a selector names its own as standing in.</summary>
    public void Reach(HtmlSelector selector)
    {
        selector.Reached++;
        Kept(selector).Add((selector, selector.Reached));
    }

    /// <summary>Takes back the last of what was noted of a selector, once its element is closed.</summary>
    public void Leave(HtmlSelector selector)
    {
        var kept = Kept(selector);
        kept.RemoveAt(kept.Count - 1);
        selector.Reached--;
    }

    // What a selector is kept with, by the element it is looking for.
    List<(HtmlSelector Selector, int Position)> Kept(HtmlSelector selector)
    {
        var compound = selector.Compounds[selector.Reached];
        var (names, name) = compound switch
        {
            {Ids: [var id, ..]} => (ids, id),
            {Classes: [var first, ..]} => (classes, first),
            _ => (types, compound.Type ?? "a")
        };
        if (!names.TryGetValue(name, out var kept))
        {
            kept = [];
            names.Add(name, kept);
        }

        return kept;
    }

    // A sheet may stand in an HTML comment, for browsers that knew of none.
    static string WithoutComments(string text)
    {
        if (!text.Contains("/*", StringComparison.Ordinal) &&
            !text.Contains("<!--", StringComparison.Ordinal) &&
            !text.Contains("-->", StringComparison.Ordinal))
        {
            return text;
        }

        var builder = new StringBuilder(text.Length);
        var quote = '\0';
        for (var i = 0; i < text.Length; i++)
        {
            var character = text[i];
            if (quote != '\0')
            {
                quote = character == quote || character == '\n' ? '\0' : quote;
            }
            else if (character is '"' or '\'')
            {
                quote = character;
            }
            else if (character == '/' && string.CompareOrdinal(text, i, "/*", 0, 2) == 0)
            {
                var end = text.IndexOf("*/", i + 2, StringComparison.Ordinal);
                if (end < 0)
                {
                    break;
                }

                i = end + 1;
                character = ' ';
            }
            else if (character == '<' && string.CompareOrdinal(text, i, "<!--", 0, 4) == 0)
            {
                i += 3;
                character = ' ';
            }
            else if (character == '-' && string.CompareOrdinal(text, i, "-->", 0, 3) == 0)
            {
                i += 2;
                character = ' ';
            }

            builder.Append(character);
        }

        return builder.ToString();
    }
}
