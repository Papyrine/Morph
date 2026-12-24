/// <summary>
/// The CSS <c>line-height</c> in force where something stands, and what kind of line spacing Word makes of it
/// (Word-probed 2026-12-24; docs/html-import.md, Line height).
/// </summary>
sealed record HtmlLineHeight
{
    /// <summary>The multiple of the font's own line a number or a percentage asks for.</summary>
    double? Multiplier { get; init; }

    /// <summary>The height a length asks for.</summary>
    double? Points { get; init; }

    /// <summary>Whether <see cref="Points"/> is all a line is given rather than the least.</summary>
    bool IsExact { get; init; }

    /// <summary>
    /// Whether <c>mso-line-height-rule: exactly</c> holds, which a length written here or further in takes. It
    /// changes nothing of a height that comes from further out.
    /// </summary>
    bool AsksExact { get; init; }

    /// <summary>
    /// What an element's style makes of the line height around it. <paramref name="fontSizePoints"/> is the size
    /// of the element's own text, which an <c>em</c> is of.
    /// </summary>
    public static HtmlLineHeight? Read(HtmlStyle style, double fontSizePoints, HtmlLineHeight? around)
    {
        var declared = style[HtmlProperty.LineHeight];
        var rule = style[HtmlProperty.LineHeightRule];
        if (declared == null &&
            rule == null)
        {
            return around;
        }

        var height = around ?? new HtmlLineHeight();
        if (rule != null)
        {
            height = height with
            {
                AsksExact = rule == "exactly"
            };
        }

        if (declared == null)
        {
            return height;
        }

        if (declared.Equals("normal", StringComparison.OrdinalIgnoreCase))
        {
            return height.Times(1);
        }

        if ((HtmlLength.Number(declared) ?? HtmlLength.Fraction(declared)) is { } multiplier)
        {
            return height.Times(multiplier);
        }

        if (!HtmlLength.TryParse(declared, fontSizePoints, out var points))
        {
            return height;
        }

        return height with
        {
            Multiplier = null,
            Points = points,
            IsExact = height.AsksExact
        };
    }

    /// <summary>Whether a CSS value is a line height: <c>normal</c>, or a number, a percentage or a length of 0 or more.</summary>
    public static bool IsHeight(CharSpan value) =>
        value.Equals("normal", StringComparison.OrdinalIgnoreCase) ||
        (HtmlLength.Number(value) ?? HtmlLength.Fraction(value)) >= 0 ||
        (HtmlLength.TryParse(value, HtmlTextDefaults.FontSizePoints, out var points) && points >= 0);

    /// <summary>A paragraph with its lines this high.</summary>
    public ParagraphProperties Over(ParagraphProperties paragraph)
    {
        if (Points is { } points)
        {
            return paragraph with
            {
                LineSpacingRule = IsExact ? LineSpacingRule.Exactly : LineSpacingRule.AtLeast,
                LineSpacingPoints = points,
                LineSpacingMultiplier = 1
            };
        }

        if (Multiplier is { } multiplier)
        {
            return paragraph with
            {
                LineSpacingRule = LineSpacingRule.Auto,
                LineSpacingPoints = 0,
                LineSpacingMultiplier = multiplier
            };
        }

        return paragraph;
    }

    HtmlLineHeight Times(double multiplier) =>
        this with
        {
            Multiplier = multiplier,
            Points = null,
            IsExact = false
        };
}
