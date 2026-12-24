namespace Morph;

/// <summary>
/// Writes what RTF says of text, paragraphs and cells as the properties of a Word file, each where it differs from
/// what is under it: RTF writes a paragraph's style out in the paragraph, and Word takes what is as the style has it
/// for the style's.
/// </summary>
sealed class RtfMarkup
{
    /// <summary>The font table.</summary>
    public Dictionary<int, RtfFont> Fonts { get; } = [];

    /// <summary>The colour table, whose first is the automatic colour as a rule.</summary>
    public List<RtfColor> Colors { get; } = [];

    /// <summary>What <paramref name="look"/> says of text that <paramref name="below"/> does not, as <c>w:rPr</c> has it.</summary>
    public void AppendCharacter(StringBuilder markup, RtfCharacter look, RtfCharacter below)
    {
        AppendFonts(markup, look, below);
        AppendSwitch(markup, "b", look.Bold, below.Bold);
        AppendSwitch(markup, "bCs", look.ComplexBold, below.ComplexBold);
        AppendSwitch(markup, "i", look.Italic, below.Italic);
        AppendSwitch(markup, "iCs", look.ComplexItalic, below.ComplexItalic);
        AppendSwitch(markup, "caps", look.Caps, below.Caps);
        AppendSwitch(markup, "smallCaps", look.SmallCaps, below.SmallCaps);
        AppendSwitch(markup, "strike", look.Strike, below.Strike);
        AppendSwitch(markup, "dstrike", look.DoubleStrike, below.DoubleStrike);
        AppendSwitch(markup, "outline", look.Outline, below.Outline);
        AppendSwitch(markup, "shadow", look.Shadow, below.Shadow);
        AppendSwitch(markup, "emboss", look.Emboss, below.Emboss);
        AppendSwitch(markup, "imprint", look.Imprint, below.Imprint);
        AppendSwitch(markup, "vanish", look.Hidden, below.Hidden);
        if (look.Color != below.Color)
        {
            markup.Append("<w:color");
            AppendColor(markup, look.Color, "val");
            markup.Append("/>");
        }

        AppendNumber(markup, "spacing", look.Spacing, below.Spacing);
        AppendNumber(markup, "w", look.Scale, below.Scale);
        AppendNumber(markup, "kern", look.Kerning, below.Kerning);
        AppendNumber(markup, "position", look.Position, below.Position);
        if (look.Size > 0)
        {
            AppendNumber(markup, "sz", look.Size, below.Size);
        }

        if (look.ComplexSize > 0)
        {
            AppendNumber(markup, "szCs", look.ComplexSize, below.ComplexSize);
        }

        // A highlight is one of sixteen colours, and any other is what Word shades the text with
        var highlight = HighlightOf(look.Highlight);
        if (highlight != HighlightOf(below.Highlight))
        {
            markup.Append($"""<w:highlight w:val="{highlight ?? "none"}"/>""");
        }

        if (look.Underline != below.Underline ||
            look.UnderlineColor != below.UnderlineColor)
        {
            markup.Append($"""<w:u w:val="{look.Underline ?? "none"}" """);
            if (look.UnderlineColor != 0)
            {
                AppendColor(markup, look.UnderlineColor, "color");
            }

            markup.Append("/>");
        }

        if (look.Border != below.Border)
        {
            AppendBorder(markup, "bdr", look.Border, "none");
        }

        var shading = highlight == null && look.Highlight != 0 ? new(look.Highlight, 0, 0, null) : look.Shading;
        if (shading != below.Shading)
        {
            AppendShading(markup, shading);
        }

        if (look.Vertical != below.Vertical)
        {
            markup.Append($"""<w:vertAlign w:val="{look.Vertical ?? "baseline"}"/>""");
        }

        AppendSwitch(markup, "rtl", look.RightToLeft, below.RightToLeft);
    }

    /// <summary>
    /// What <paramref name="format"/> says of a paragraph that <paramref name="below"/> does not, as <c>w:pPr</c>
    /// has it but for the style it begins with and the mark's look it ends in.
    /// </summary>
    public void AppendParagraph(StringBuilder markup, RtfParagraph format, RtfParagraph below)
    {
        AppendSwitch(markup, "keepNext", format.KeepNext, below.KeepNext);
        AppendSwitch(markup, "keepLines", format.KeepLines, below.KeepLines);
        AppendSwitch(markup, "pageBreakBefore", format.PageBreakBefore, below.PageBreakBefore);
        AppendSwitch(markup, "widowControl", format.WidowControl, below.WidowControl);
        if (format.List != below.List ||
            (format.List != 0 && format.ListLevel != below.ListLevel))
        {
            markup.Append($"""<w:numPr><w:ilvl w:val="{format.ListLevel}"/><w:numId w:val="{format.List}"/></w:numPr>""");
        }

        AppendSwitch(markup, "suppressLineNumbers", format.NoLineNumbers, below.NoLineNumbers);
        if (format.Top != below.Top ||
            format.LeftSide != below.LeftSide ||
            format.Bottom != below.Bottom ||
            format.RightSide != below.RightSide ||
            format.Between != below.Between)
        {
            markup.Append("<w:pBdr>");
            AppendBorder(markup, "top", format.Top);
            AppendBorder(markup, "left", format.LeftSide);
            AppendBorder(markup, "bottom", format.Bottom);
            AppendBorder(markup, "right", format.RightSide);
            AppendBorder(markup, "between", format.Between);
            markup.Append("</w:pBdr>");
        }

        if (format.Shading != below.Shading)
        {
            AppendShading(markup, format.Shading);
        }

        AppendTabs(markup, format.Tabs, below.Tabs);
        AppendSwitch(markup, "suppressAutoHyphens", format.NoHyphens, below.NoHyphens);
        AppendSwitch(markup, "bidi", format.RightToLeft, below.RightToLeft);
        AppendSpacing(markup, format, below);
        if (format.Left != below.Left ||
            format.Right != below.Right ||
            format.First != below.First)
        {
            markup.Append($"""<w:ind w:left="{format.Left}" w:right="{format.Right}" {(format.First < 0 ? "w:hanging" : "w:firstLine")}="{Math.Abs((long) format.First)}"/>""");
        }

        AppendSwitch(markup, "contextualSpacing", format.Contextual, below.Contextual);
        if (format.Alignment != below.Alignment)
        {
            markup.Append($"""<w:jc w:val="{format.Alignment}"/>""");
        }

        AppendNumber(markup, "outlineLvl", format.OutlineLevel, below.OutlineLevel);
    }

    static void AppendSpacing(StringBuilder markup, RtfParagraph format, RtfParagraph below)
    {
        var spacing = new StringBuilder();
        if (format.Before != below.Before ||
            format.BeforeAuto != below.BeforeAuto)
        {
            spacing.Append($""" w:before="{format.Before}" w:beforeAutospacing="{(format.BeforeAuto ? 1 : 0)}" """);
        }

        if (format.After != below.After ||
            format.AfterAuto != below.AfterAuto)
        {
            spacing.Append($""" w:after="{format.After}" w:afterAutospacing="{(format.AfterAuto ? 1 : 0)}" """);
        }

        if (LineOf(format) is var line &&
            line != LineOf(below))
        {
            spacing.Append($""" w:line="{line.Value}" w:lineRule="{line.Rule}" """);
        }

        if (spacing.Length > 0)
        {
            markup.Append("<w:spacing").Append(spacing).Append("/>");
        }
    }

    static (long Value, string Rule) LineOf(RtfParagraph format) =>
        format switch
        {
            {Line: 0} => (240, "auto"),
            {LineIsMultiple: true} => (Math.Abs((long) format.Line), "auto"),
            {Line: < 0} => (-(long) format.Line, "exact"),
            _ => (format.Line, "atLeast")
        };

    static void AppendTabs(StringBuilder markup, IReadOnlyList<RtfTab> tabs, IReadOnlyList<RtfTab> below)
    {
        if (tabs.SequenceEqual(below))
        {
            return;
        }

        markup.Append("<w:tabs>");
        foreach (var tab in below.Where(_ => tabs.All(own => own.Position != _.Position)))
        {
            markup.Append($"""<w:tab w:val="clear" w:pos="{tab.Position}"/>""");
        }

        foreach (var tab in tabs)
        {
            markup.Append($"""<w:tab w:val="{tab.Kind}"{(tab.Leader == null ? "" : $" w:leader=\"{tab.Leader}\"")} w:pos="{tab.Position}"/>""");
        }

        markup.Append("</w:tabs>");
    }

    void AppendFonts(StringBuilder markup, RtfCharacter look, RtfCharacter below)
    {
        var fonts = new StringBuilder();
        Append("ascii", look.Font, below.Font);
        Append("hAnsi", look.HighFont, below.HighFont);
        Append("eastAsia", look.EastAsiaFont, below.EastAsiaFont);
        Append("cs", look.ComplexFont, below.ComplexFont);
        if (fonts.Length > 0)
        {
            markup.Append("<w:rFonts").Append(fonts).Append("/>");
        }

        void Append(string slot, int font, int under)
        {
            if (font == under ||
                font == RtfCharacter.Unsaid)
            {
                return;
            }

            // One face is in the table once for each character set it is used in
            var known = FontOf(font);
            if (under != RtfCharacter.Unsaid &&
                FontOf(under) is var other &&
                (known.Name, known.Theme) == (other.Name, other.Theme))
            {
                return;
            }

            if (known.Theme == null)
            {
                fonts.Append($" w:{slot}=\"").AppendEscaped(known.Name).Append('"');
            }
            else
            {
                fonts.Append($" w:{(slot == "cs" ? "cstheme" : slot + "Theme")}=\"{known.Theme}\"");
            }
        }
    }

    /// <summary>The font of this number, or the one Word reads text of a font the table does not have in.</summary>
    public RtfFont FontOf(int number) =>
        Fonts.GetValueOrDefault(number) ?? missing;

    static readonly RtfFont missing = new("Times New Roman");

    static void AppendSwitch(StringBuilder markup, string name, bool on, bool below)
    {
        if (on != below)
        {
            markup.Append($"<w:{name}{(on ? "" : " w:val=\"0\"")}/>");
        }
    }

    static void AppendNumber(StringBuilder markup, string name, int value, int below)
    {
        if (value != below)
        {
            markup.Append($"""<w:{name} w:val="{value}"/>""");
        }
    }

    /// <summary>
    /// A border under its name in OOXML. One of no kind is <paramref name="none"/>, or left unsaid without that.
    /// </summary>
    public void AppendBorder(StringBuilder markup, string name, RtfBorder? border, string? none = null)
    {
        if (border?.Kind == null)
        {
            if (none != null)
            {
                markup.Append($"""<w:{name} w:val="{none}"/>""");
            }

            return;
        }

        // Twips to eighths of a point and to points
        markup.Append($"""<w:{name} w:val="{border.Kind}" w:sz="{Math.Clamp((border.Width * 2L + 2) / 5, 2, 96)}" w:space="{Math.Clamp(border.Space / 20, 0, 31)}" """);
        AppendColor(markup, border.Color, "color");
        markup.Append("/>");
    }

    public void AppendShading(StringBuilder markup, RtfShading shading)
    {
        markup.Append($"""<w:shd w:val="{shading.Name}" """);
        AppendColor(markup, shading.Pattern, "color");
        markup.Append(' ');
        AppendColor(markup, shading.Fill, "fill");
        markup.Append("/>");
    }

    // A colour as attributes: its value, and the theme's it follows with the tint and the shade of that
    void AppendColor(StringBuilder markup, int index, string value)
    {
        var color = index >= 0 && index < Colors.Count ? Colors[index] : default;
        markup.Append($" w:{value}=\"{color.Hex ?? "auto"}\"");
        if (color.Theme == null)
        {
            return;
        }

        var (attribute, prefix) = value == "fill" ? ("themeFill", "themeFill") : ("themeColor", "theme");
        markup.Append($" w:{attribute}=\"{color.Theme}\"");
        if (color.Tint is >= 0 and < 255)
        {
            markup.Append($" w:{prefix}Tint=\"{color.Tint:X2}\"");
        }

        if (color.Shade is >= 0 and < 255)
        {
            markup.Append($" w:{prefix}Shade=\"{color.Shade:X2}\"");
        }
    }

    string? HighlightOf(int index) =>
        index <= 0 || index >= Colors.Count
            ? null
            : Colors[index].Hex switch
            {
                "000000" => "black",
                "0000FF" => "blue",
                "00FFFF" => "cyan",
                "00FF00" => "green",
                "FF00FF" => "magenta",
                "FF0000" => "red",
                "FFFF00" => "yellow",
                "FFFFFF" => "white",
                "000080" => "darkBlue",
                "008080" => "darkCyan",
                "008000" => "darkGreen",
                "800080" => "darkMagenta",
                "800000" => "darkRed",
                "808000" => "darkYellow",
                "808080" => "darkGray",
                "C0C0C0" => "lightGray",
                _ => null
            };
}
