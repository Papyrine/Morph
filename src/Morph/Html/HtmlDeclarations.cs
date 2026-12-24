/// <summary>
/// Reads the declarations of a style, <c>color: red; margin: 0 1em</c>, taking each shorthand apart into the
/// properties it stands for. A value that is none of its property's, a property that is not read and what is no
/// declaration at all are left out, so that what was said before them stands (Word-probed 2026-12-24;
/// docs/html-import.md, Style).
/// </summary>
static class HtmlDeclarations
{
    /// <summary>The value of a background, or of a border's colour, that is seen through.</summary>
    public const string Transparent = "transparent";

    /// <summary>The value of a border's colour that is its element's text's.</summary>
    public const string TextColor = "currentcolor";

    // Longer than any property's name, and than any of the words that are values.
    const int longestName = 24;

    // A value as it is kept, null when it is none of its property's.
    delegate string? ValueReader(CharSpan value);

    public static HtmlStyle Read(CharSpan text)
    {
        HtmlStyle? style = null;
        while (!text.IsEmpty)
        {
            var declaration = Take(ref text, ';');
            var colon = declaration.IndexOf(':');
            if (colon <= 0)
            {
                continue;
            }

            var value = declaration[(colon + 1)..].Trim();
            var isImportant = TakeImportance(ref value);
            if (!value.IsEmpty)
            {
                Declare(style ??= new(), declaration[..colon].Trim(), value, isImportant);
            }
        }

        return style ?? HtmlStyle.None;
    }

    /// <summary>
    /// Takes the text up to <paramref name="end"/>, and that itself, off the front of <paramref name="text"/>. What
    /// stands in quotes or in parentheses is not looked at: a <c>data:</c> address has a semicolon of its own.
    /// </summary>
    public static CharSpan Take(ref CharSpan text, char end)
    {
        var index = IndexOf(text, end, end);
        if (index < 0)
        {
            var all = text;
            text = default;
            return all;
        }

        var taken = text[..index];
        text = text[(index + 1)..];
        return taken;
    }

    /// <summary>
    /// Where the first of two characters stands in a style that is in no quotes, parentheses or braces, below zero
    /// where neither does. A space stands for any white space.
    /// </summary>
    public static int IndexOf(CharSpan text, char end, char otherEnd)
    {
        var quote = '\0';
        var depth = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var character = text[i];
            if (quote != '\0')
            {
                // Quotes that the line leaves open end with it, as in CSS, rather than hold all that is left.
                quote = character == quote || character == '\n' ? '\0' : quote;
            }
            else if (depth == 0 &&
                     (character == end || character == otherEnd || (end == ' ' && char.IsWhiteSpace(character))))
            {
                return i;
            }
            else if (character is '"' or '\'')
            {
                quote = character;
            }
            else if (character is '(' or '{')
            {
                depth++;
            }
            else if (character is ')' or '}')
            {
                depth = Math.Max(0, depth - 1);
            }
        }

        return -1;
    }

    // The next of a value's words, empty once there is none.
    static CharSpan TakeWord(ref CharSpan value)
    {
        value = value.TrimStart();
        return Take(ref value, ' ');
    }

    static bool TakeImportance(ref CharSpan value)
    {
        const string important = "important";
        if (!value.EndsWith(important, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var rest = value[..^important.Length].TrimEnd();
        if (rest is not [.., '!'])
        {
            return false;
        }

        value = rest[..^1].TrimEnd();
        return true;
    }

    static void Declare(HtmlStyle style, CharSpan name, CharSpan value, bool isImportant)
    {
        Span<char> lower = stackalloc char[longestName];
        if (name.Length > lower.Length)
        {
            return;
        }

        lower = lower[..name.ToLowerInvariant(lower)];
        switch (lower)
        {
            case "color":
                Set(HtmlProperty.Color, HtmlParser.NormalizeColor(value));
                break;
            case "background-color":
                Set(HtmlProperty.BackgroundColor, Fill(value));
                break;
            // Its colour, wherever in it that stands; one with none leaves the background as it was.
            case "background":
                Set(HtmlProperty.BackgroundColor, First(value, Fill));
                break;
            case "font-family":
                Set(HtmlProperty.FontFamily, Family(value));
                break;
            case "font-size":
                Set(HtmlProperty.FontSize, Size(value));
                break;
            case "font-weight":
                Set(HtmlProperty.FontWeight, Weight(value));
                break;
            case "font-style":
                Set(HtmlProperty.FontStyle, Slant(value));
                break;
            case "font-variant":
                Set(HtmlProperty.FontVariant, Capitals(value));
                break;
            case "font":
                DeclareFont(style, value, isImportant);
                break;
            case "text-decoration":
                Set(HtmlProperty.TextDecoration, Decoration(value));
                break;
            case "text-align":
                Set(HtmlProperty.TextAlign, Word(value) is "left" or "right" or "center" or "justify" ? Word(value) : null);
                break;
            case "text-indent":
                Set(HtmlProperty.TextIndent, Length(value));
                break;
            case "line-height":
                Set(HtmlProperty.LineHeight, LineHeight(value));
                break;
            case "mso-line-height-rule":
                Set(HtmlProperty.LineHeightRule, Word(value));
                break;
            case "white-space":
                Set(HtmlProperty.WhiteSpace, Word(value));
                break;
            case "display":
                Set(HtmlProperty.Display, Word(value));
                break;
            case "mso-hide":
                Set(HtmlProperty.Hide, Word(value));
                break;
            case "list-style-type":
                Set(HtmlProperty.ListStyleType, Marker(value));
                break;
            case "list-style":
                Set(HtmlProperty.ListStyleType, First(value, Marker));
                break;
            case "vertical-align":
                Set(HtmlProperty.VerticalAlign, Word(value));
                break;
            case "width":
                Set(HtmlProperty.Width, Length(value));
                break;
            case "height":
                Set(HtmlProperty.Height, Length(value));
                break;
            case "border-collapse":
                Set(HtmlProperty.BorderCollapse, Word(value));
                break;
            case "caption-side":
                Set(HtmlProperty.CaptionSide, Word(value));
                break;
            case "margin":
                DeclareSides(style, HtmlProperty.MarginTop, value, Margin, isImportant);
                break;
            case "margin-top":
                Set(HtmlProperty.MarginTop, Margin(value));
                break;
            case "margin-right":
                Set(HtmlProperty.MarginRight, Margin(value));
                break;
            case "margin-bottom":
                Set(HtmlProperty.MarginBottom, Margin(value));
                break;
            case "margin-left":
                Set(HtmlProperty.MarginLeft, Margin(value));
                break;
            case "padding":
                DeclareSides(style, HtmlProperty.PaddingTop, value, Length, isImportant);
                break;
            case "padding-top":
                Set(HtmlProperty.PaddingTop, Length(value));
                break;
            case "padding-right":
                Set(HtmlProperty.PaddingRight, Length(value));
                break;
            case "padding-bottom":
                Set(HtmlProperty.PaddingBottom, Length(value));
                break;
            case "padding-left":
                Set(HtmlProperty.PaddingLeft, Length(value));
                break;
            case "border":
                DeclareBorder(style, BorderSides.All, value, isImportant);
                break;
            case "border-top":
                DeclareBorder(style, BorderSides.Top, value, isImportant);
                break;
            case "border-right":
                DeclareBorder(style, BorderSides.Right, value, isImportant);
                break;
            case "border-bottom":
                DeclareBorder(style, BorderSides.Bottom, value, isImportant);
                break;
            case "border-left":
                DeclareBorder(style, BorderSides.Left, value, isImportant);
                break;
            case "border-width":
                DeclareSides(style, HtmlProperty.BorderTopWidth, value, LineWidth, isImportant);
                break;
            case "border-top-width":
                Set(HtmlProperty.BorderTopWidth, LineWidth(value));
                break;
            case "border-right-width":
                Set(HtmlProperty.BorderRightWidth, LineWidth(value));
                break;
            case "border-bottom-width":
                Set(HtmlProperty.BorderBottomWidth, LineWidth(value));
                break;
            case "border-left-width":
                Set(HtmlProperty.BorderLeftWidth, LineWidth(value));
                break;
            case "border-style":
                DeclareSides(style, HtmlProperty.BorderTopStyle, value, LineStyle, isImportant);
                break;
            case "border-top-style":
                Set(HtmlProperty.BorderTopStyle, LineStyle(value));
                break;
            case "border-right-style":
                Set(HtmlProperty.BorderRightStyle, LineStyle(value));
                break;
            case "border-bottom-style":
                Set(HtmlProperty.BorderBottomStyle, LineStyle(value));
                break;
            case "border-left-style":
                Set(HtmlProperty.BorderLeftStyle, LineStyle(value));
                break;
            case "border-color":
                DeclareSides(style, HtmlProperty.BorderTopColor, value, LineColor, isImportant);
                break;
            case "border-top-color":
                Set(HtmlProperty.BorderTopColor, LineColor(value));
                break;
            case "border-right-color":
                Set(HtmlProperty.BorderRightColor, LineColor(value));
                break;
            case "border-bottom-color":
                Set(HtmlProperty.BorderBottomColor, LineColor(value));
                break;
            case "border-left-color":
                Set(HtmlProperty.BorderLeftColor, LineColor(value));
                break;
        }

        void Set(HtmlProperty property, string? read)
        {
            if (read != null)
            {
                style.Set(property, read, isImportant);
            }
        }
    }

    /// <summary>
    /// The <c>font</c> shorthand: a style, a variant and a weight in any order, the size with a line height after a
    /// slash, and the family. One without a size says nothing in Word but of its style, and one with a word before
    /// its size that is none of these says nothing at all. Neither puts back what it leaves out, as a browser does:
    /// <c>&lt;h1 style="font: 30pt Arial"&gt;</c> stays bold.
    /// </summary>
    static void DeclareFont(HtmlStyle style, CharSpan value, bool isImportant)
    {
        string? weight = null;
        string? slant = null;
        string? capitals = null;
        string? size = null;
        string? lineHeight = null;
        while (size == null)
        {
            var word = TakeWord(ref value);
            if (word.IsEmpty)
            {
                break;
            }

            if (word.Equals("normal", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (Weight(word) is { } heavy)
            {
                weight = heavy;
            }
            else if (Slant(word) is { } leaning)
            {
                slant = leaning;
            }
            else if (Capitals(word) is { } small)
            {
                capitals = small;
            }
            else
            {
                var slash = word.IndexOf('/');
                var height = slash < 0 ? default : word[(slash + 1)..];
                size = ShorthandSize(slash < 0 ? word : word[..slash]);
                if (size == null)
                {
                    return;
                }

                // Spaces may stand on either side of the slash.
                var rest = value.TrimStart();
                if (slash < 0 &&
                    rest is ['/', ..])
                {
                    slash = 0;
                    value = rest[1..];
                }

                if (slash >= 0 &&
                    height.IsEmpty)
                {
                    height = TakeWord(ref value);
                }

                lineHeight = LineHeight(height);
            }
        }

        Set(HtmlProperty.FontWeight, weight);
        Set(HtmlProperty.FontStyle, slant);
        Set(HtmlProperty.FontVariant, capitals);
        Set(HtmlProperty.FontSize, size);
        Set(HtmlProperty.LineHeight, lineHeight);
        Set(HtmlProperty.FontFamily, Family(value));

        void Set(HtmlProperty property, string? read)
        {
            if (read != null)
            {
                style.Set(property, read, isImportant);
            }
        }
    }

    // A number alone is a size in a font-size and none here.
    static string? ShorthandSize(CharSpan value) =>
        HtmlLength.Number(value) == null ? Size(value) : null;

    // The one to four values of a box: all sides, or the upright and the level, or the top, the level and the
    // bottom, or each. One that is no value leaves them all out.
    static void DeclareSides(HtmlStyle style, HtmlProperty first, CharSpan value, ValueReader reader, bool isImportant)
    {
        string? top = null;
        string? right = null;
        string? bottom = null;
        string? left = null;
        for (var i = 0; ; i++)
        {
            var word = TakeWord(ref value);
            if (word.IsEmpty)
            {
                break;
            }

            if (i > 3 ||
                reader(word) is not { } read)
            {
                return;
            }

            switch (i)
            {
                case 0:
                    top = read;
                    break;
                case 1:
                    right = read;
                    break;
                case 2:
                    bottom = read;
                    break;
                default:
                    left = read;
                    break;
            }
        }

        if (top == null)
        {
            return;
        }

        right ??= top;
        style.Set(first + (int) HtmlSide.Top, top, isImportant);
        style.Set(first + (int) HtmlSide.Right, right, isImportant);
        style.Set(first + (int) HtmlSide.Bottom, bottom ?? top, isImportant);
        style.Set(first + (int) HtmlSide.Left, left ?? right, isImportant);
    }

    // A border's width, style and colour in any order, each back to its first value where it is left out: one that
    // says no style draws nothing, whatever else it says.
    static void DeclareBorder(HtmlStyle style, BorderSides sides, CharSpan value, bool isImportant)
    {
        var width = "medium";
        var line = "none";
        var color = TextColor;
        while (true)
        {
            var word = TakeWord(ref value);
            if (word.IsEmpty)
            {
                break;
            }

            if (LineStyle(word) is { } named)
            {
                line = named;
            }
            else if (LineWidth(word) is { } wide)
            {
                width = wide;
            }
            else if (LineColor(word) is { } tint)
            {
                color = tint;
            }
            else
            {
                return;
            }
        }

        for (var side = HtmlSide.Top; side <= HtmlSide.Left; side++)
        {
            if ((sides & (BorderSides) (1 << (int) side)) == 0)
            {
                continue;
            }

            style.Set(HtmlProperty.BorderTopWidth + (int) side, width, isImportant);
            style.Set(HtmlProperty.BorderTopStyle + (int) side, line, isImportant);
            style.Set(HtmlProperty.BorderTopColor + (int) side, color, isImportant);
        }
    }

    // The first of a value's words that is one the property takes.
    static string? First(CharSpan value, ValueReader reader)
    {
        while (true)
        {
            var word = TakeWord(ref value);
            if (word.IsEmpty)
            {
                return null;
            }

            if (reader(word) is { } read)
            {
                return read;
            }
        }
    }

    // A value that is one word, in lower case. What only says to take a value from elsewhere is as good as nothing
    // said, as in Word: `color: inherit` leaves a link blue.
    static string? Word(CharSpan value)
    {
        Span<char> lower = stackalloc char[longestName];
        if (value.Length > lower.Length)
        {
            return null;
        }

        lower = lower[..value.ToLowerInvariant(lower)];
        if (lower is "inherit" or "initial" or "unset" or "revert")
        {
            return null;
        }

        return lower.ToString();
    }

    static string? Fill(CharSpan value) =>
        value.Equals(Transparent, StringComparison.OrdinalIgnoreCase) ? Transparent : HtmlParser.NormalizeColor(value);

    static string? Size(CharSpan value) =>
        HtmlLength.FontSize(value, HtmlTextDefaults.FontSizePoints) == null ? null : value.ToString();

    static string? Weight(CharSpan value)
    {
        if (HtmlLength.Number(value) is { } number)
        {
            return number is >= 1 and <= 1000 ? number >= 600 ? "bold" : "normal" : null;
        }

        return Word(value) switch
        {
            "bold" or "bolder" => "bold",
            "normal" or "lighter" => "normal",
            _ => null
        };
    }

    static string? Slant(CharSpan value) =>
        Word(value) switch
        {
            "italic" or "oblique" => "italic",
            "normal" => "normal",
            _ => null
        };

    static string? Capitals(CharSpan value) =>
        Word(value) switch
        {
            "small-caps" => "small-caps",
            "normal" => "normal",
            _ => null
        };

    // The lines it draws, among whatever it says of how they look.
    static string? Decoration(CharSpan value)
    {
        var under = value.Contains("underline", StringComparison.OrdinalIgnoreCase);
        var through = value.Contains("line-through", StringComparison.OrdinalIgnoreCase);
        if (under || through)
        {
            return under ? through ? "underline line-through" : "underline" : "line-through";
        }

        return Word(value) is "none" or "overline" or "blink" ? Word(value) : null;
    }

    // A family's name of a list: the first, but for the names of no font by which a browser is asked for the
    // system's own. The families every browser has under a name of CSS's own are Word's faces for them.
    public static string? Family(CharSpan value)
    {
        while (!value.IsEmpty)
        {
            var name = Take(ref value, ',').Trim().Trim("'\"").Trim();
            if (name.IsEmpty ||
                name[0] == '-' ||
                name.StartsWith("ui-", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            switch (Word(name))
            {
                case null when name.Length <= longestName:
                case "system-ui" or "blinkmacsystemfont" or "cursive" or "fantasy":
                    continue;
                case "serif":
                    return "Times New Roman";
                case "sans-serif":
                    return "Arial";
                case "monospace":
                    return "Courier New";
                default:
                    return name.ToString();
            }
        }

        return null;
    }

    static string? LineHeight(CharSpan value) =>
        HtmlLineHeight.IsHeight(value) ? value.ToString() : null;

    static string? Marker(CharSpan value) =>
        Word(value) is { } name && HtmlParser.MarkerNamed(name) != null ? name : null;

    static string? Length(CharSpan value) =>
        HtmlLength.IsLength(value) ? value.ToString() : null;

    static string? Margin(CharSpan value) =>
        value.Equals("auto", StringComparison.OrdinalIgnoreCase) ? "auto" : Length(value);

    static string? LineWidth(CharSpan value) =>
        Word(value) is "thin" or "medium" or "thick" ? Word(value) : Length(value);

    static string? LineStyle(CharSpan value) =>
        Word(value) is "none" or "hidden" or "dotted" or "dashed" or "solid" or "double" or "groove" or "ridge" or "inset" or "outset"
            ? Word(value)
            : null;

    // Word names the colour of the text it writes borders in `windowtext`.
    static string? LineColor(CharSpan value) =>
        Word(value) switch
        {
            Transparent => Transparent,
            TextColor or "windowtext" => TextColor,
            _ => HtmlParser.NormalizeColor(value)
        };
}
