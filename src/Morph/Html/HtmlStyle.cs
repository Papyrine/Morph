using System.Numerics;

/// <summary>
/// What CSS says of an element, a value to each <see cref="HtmlProperty"/> it says anything of. The values are those
/// <see cref="HtmlDeclarations"/> found to be of their property, colours as six digits and the rest in lower case, so
/// that what reads them has no wrong ones to look out for.
/// </summary>
sealed class HtmlStyle
{
    readonly string?[] values = new string?[(int) HtmlProperty.BorderLeftColor + 1];

    // A bit for each property whose value is !important, and one for each that has a value.
    ulong important;

    ulong declared;

    /// <summary>The style of an element that has none. Nothing is ever set in it.</summary>
    public static HtmlStyle None { get; } = new();

    public string? this[HtmlProperty property] => values[(int) property];

    /// <summary>
    /// Whether this is of an element that is not shown. Word hides text by either of these (<c>mso-hide</c> is its
    /// own, which mail puts beside <c>display:none</c> on the preview line it opens with), and prints what is
    /// <c>visibility:hidden</c>.
    /// </summary>
    public bool IsHidden =>
        this[HtmlProperty.Display] == "none" ||
        this[HtmlProperty.Hide] == "all";

    /// <summary>Has a property say something, unless it says something more important.</summary>
    public void Set(HtmlProperty property, string value, bool isImportant)
    {
        var bit = 1UL << (int) property;
        if ((important & bit) != 0 &&
            !isImportant)
        {
            return;
        }

        values[(int) property] = value;
        declared |= bit;
        if (isImportant)
        {
            important |= bit;
        }
    }

    /// <summary>
    /// This with what another says over it, but where this is <c>!important</c> and the other is not.
    /// </summary>
    public HtmlStyle With(HtmlStyle over)
    {
        var style = new HtmlStyle
        {
            important = important,
            declared = declared
        };
        values.CopyTo(style.values);
        for (var bits = over.declared; bits != 0; bits &= bits - 1)
        {
            var property = BitOperations.TrailingZeroCount(bits);
            style.Set((HtmlProperty) property, over.values[property]!, (over.important & 1UL << property) != 0);
        }

        return style;
    }

    /// <summary>
    /// The size this sets text at, or null when it says none. <paramref name="around"/> is the size of the text the
    /// element stands in, which a relative one is of.
    /// </summary>
    public double? FontSize(double around) =>
        this[HtmlProperty.FontSize] is { } size ? HtmlLength.FontSize(size, around) : null;

    /// <summary>What <c>text-align</c> this says, null when it says none.</summary>
    public TextAlignment? Alignment =>
        this[HtmlProperty.TextAlign] switch
        {
            null => null,
            "center" => TextAlignment.Center,
            "right" => TextAlignment.Right,
            "justify" => TextAlignment.Justify,
            _ => TextAlignment.Left
        };

    /// <summary>Whether white space in the element's text stands as it is typed, null when this does not say.</summary>
    public bool? KeepsWhitespace => this[HtmlProperty.WhiteSpace]?.StartsWith("pre", StringComparison.Ordinal);

    /// <summary>The colour behind the element, null when this says none or says it is transparent.</summary>
    public string? Fill =>
        this[HtmlProperty.BackgroundColor] is { } fill and not HtmlDeclarations.Transparent ? fill : null;

    /// <summary>
    /// The look of text with what this says of its characters over it. Its size is apart (<see cref="FontSize"/>), and
    /// so is what is behind it, which for a block is behind its whole paragraph.
    /// </summary>
    public RunProperties Over(RunProperties look)
    {
        const ulong ofText =
            1UL << (int) HtmlProperty.Color |
            1UL << (int) HtmlProperty.FontFamily |
            1UL << (int) HtmlProperty.FontWeight |
            1UL << (int) HtmlProperty.FontStyle |
            1UL << (int) HtmlProperty.FontVariant |
            1UL << (int) HtmlProperty.TextDecoration;
        if ((declared & ofText) == 0)
        {
            return look;
        }

        return look with
        {
            ColorHex = this[HtmlProperty.Color] ?? look.ColorHex,
            FontFamily = this[HtmlProperty.FontFamily] ?? look.FontFamily,
            Bold = Says(HtmlProperty.FontWeight, "bold") ?? look.Bold,
            Italic = Says(HtmlProperty.FontStyle, "italic") ?? look.Italic,
            SmallCaps = Says(HtmlProperty.FontVariant, "small-caps") ?? look.SmallCaps,
            Underline = Decorates("underline", look.Underline),
            Strikethrough = Decorates("line-through", look.Strikethrough)
        };
    }

    bool? Says(HtmlProperty property, string value) =>
        this[property] is { } said ? said == value : null;

    // A line is drawn under or through text that has one already, until a style says none: Word has nothing of the
    // rule that an underline further out is drawn on under text whose own style says none.
    bool Decorates(string line, bool around) =>
        this[HtmlProperty.TextDecoration] switch
        {
            null => around,
            "none" => false,
            { } lines => around || lines.Contains(line, StringComparison.Ordinal)
        };

    // What Word takes a percentage of, whatever page, cell or element it stands in: of a paragraph's side margins the
    // width of an A4 page (10% is 59.5pt on pages 400, 595 and 1000pt wide, 20% 119.05), and of a text-indent and of
    // padding that of a Letter one (10% is 61.2pt). Any other margin in percent comes to next to nothing: half a point
    // for 10%, over and under a paragraph and on every side of a <div>, a <blockquote>, a <table> and the <body>.
    const double marginShareOfPoints = 595.3;

    const double shareOfPoints = 612;

    const double otherMarginShareOfPoints = 5;

    /// <summary>
    /// The margin on a side of the element in points, null when this says none or leaves the space over or under it
    /// to Word (<c>auto</c>). Nothing is drawn up over what is above it.
    /// </summary>
    /// <param name="side">Which side.</param>
    /// <param name="fontSizePoints">The size of the element's own text, which an <c>em</c> is of.</param>
    /// <param name="isParagraph">Whether the element is a paragraph, a heading, or a list or an item of one.</param>
    public double? Margin(HtmlSide side, double fontSizePoints, bool isParagraph = false)
    {
        var isLevel = side is HtmlSide.Left or HtmlSide.Right;
        if (this[HtmlProperty.MarginTop + (int) side] == "auto")
        {
            return isLevel ? 0 : null;
        }

        var margin = Length(HtmlProperty.MarginTop + (int) side, fontSizePoints, isParagraph && isLevel ? marginShareOfPoints : otherMarginShareOfPoints);
        return margin < 0 && !isLevel ? 0 : margin;
    }

    /// <summary>The padding on a side of the element in points, null when this says none.</summary>
    public double? Padding(HtmlSide side, double fontSizePoints) =>
        Length(HtmlProperty.PaddingTop + (int) side, fontSizePoints, shareOfPoints);

    /// <summary>How far the first line of a paragraph is set in, null when this does not say.</summary>
    public double? TextIndent(double fontSizePoints) =>
        Length(HtmlProperty.TextIndent, fontSizePoints, shareOfPoints);

    double? Length(HtmlProperty property, double fontSizePoints, double wholePoints)
    {
        if (this[property] is not { } value)
        {
            return null;
        }

        if (HtmlLength.Fraction(value) is { } fraction)
        {
            return fraction * wholePoints;
        }

        if (HtmlLength.TryParse(value, fontSizePoints, out var points))
        {
            return points;
        }

        return null;
    }

    /// <summary>
    /// A table's cell's padding, a side this says nothing of being <paramref name="around"/>'s, the table's; null when
    /// it says nothing of any.
    /// </summary>
    public CellSpacing? CellPadding(CellSpacing around, double fontSizePoints)
    {
        var top = Padding(HtmlSide.Top, fontSizePoints);
        var right = Padding(HtmlSide.Right, fontSizePoints);
        var bottom = Padding(HtmlSide.Bottom, fontSizePoints);
        var left = Padding(HtmlSide.Left, fontSizePoints);
        if (top == null &&
            right == null &&
            bottom == null &&
            left == null)
        {
            return null;
        }

        return new(top ?? around.Top, right ?? around.Right, bottom ?? around.Bottom, left ?? around.Left);
    }

    /// <summary>A table's cell's margin, which is more padding in Word; null when this says nothing of one.</summary>
    public CellSpacing? CellMargin(double fontSizePoints)
    {
        var top = Margin(HtmlSide.Top, fontSizePoints);
        var right = Margin(HtmlSide.Right, fontSizePoints);
        var bottom = Margin(HtmlSide.Bottom, fontSizePoints);
        var left = Margin(HtmlSide.Left, fontSizePoints);
        if (top == null &&
            right == null &&
            bottom == null &&
            left == null)
        {
            return null;
        }

        return new(top ?? 0, right ?? 0, bottom ?? 0, left ?? 0);
    }

    /// <summary>
    /// The lines round the element, its <see cref="CellBorders.Declared"/> sides those this says anything of a line
    /// for; null when that is none.
    /// </summary>
    public CellBorders? Borders(double fontSizePoints)
    {
        var sides = BorderSides.None;
        var top = Edge(HtmlSide.Top);
        var right = Edge(HtmlSide.Right);
        var bottom = Edge(HtmlSide.Bottom);
        var left = Edge(HtmlSide.Left);
        if (sides == BorderSides.None)
        {
            return null;
        }

        return new()
        {
            Top = top,
            Right = right,
            Bottom = bottom,
            Left = left,
            Declared = sides
        };

        BorderEdge Edge(HtmlSide side)
        {
            if (this[HtmlProperty.BorderTopStyle + (int) side] is not { } line)
            {
                return BorderEdge.None;
            }

            sides |= (BorderSides) (1 << (int) side);
            return Line(side, line, fontSizePoints);
        }
    }

    // A line of a CSS border as the OOXML one Word's own HTML import makes of it. Probed by round-tripping amplified
    // fixtures through Word and reading the w:pBdr/w:tcBorders back out (2026-08-24): the width is the CSS length
    // capped at Word's 6pt border maximum and stored in whole eighth-points; `double` divides the declared width
    // across its three bands (12px → w:sz 24, 3pt per line) and the 3-D pairs across their two (8px groove → w:sz
    // 24); and the style tokens land on dashed/dotted/double/threeDEngrave/threeDEmboss/inset/outset. One that says
    // no width is `medium`, which is 3pt (2026-12-24).
    BorderEdge Line(HtmlSide side, string line, double fontSizePoints)
    {
        var width = this[HtmlProperty.BorderTopWidth + (int) side] switch
        {
            "thin" => 0.75,
            null or "medium" => 3,
            "thick" => 4.5,
            { } length => HtmlLength.TryParse(length, fontSizePoints, out var points) ? points : 0
        };
        var color = this[HtmlProperty.BorderTopColor + (int) side];
        if (line is "none" or "hidden" ||
            width <= 0 ||
            color == HtmlDeclarations.Transparent)
        {
            return BorderEdge.None;
        }

        var style = line switch
        {
            "dashed" => BorderLineStyle.Dashed,
            "dotted" => BorderLineStyle.Dotted,
            "double" => BorderLineStyle.Double,
            "groove" => BorderLineStyle.ThreeDEngrave,
            "ridge" => BorderLineStyle.ThreeDEmboss,
            "inset" => BorderLineStyle.Inset,
            "outset" => BorderLineStyle.Outset,
            _ => BorderLineStyle.Single
        };
        width = style switch
        {
            BorderLineStyle.Double => width / 3,
            BorderLineStyle.ThreeDEngrave or BorderLineStyle.ThreeDEmboss => width / 2,
            _ => width
        };

        return new()
        {
            IsVisible = true,
            WidthPoints = Math.Min(6.0, Math.Round(width * 8) / 8),
            ColorHex = color is null or HtmlDeclarations.TextColor ? "000000" : color,
            Style = style
        };
    }
}
