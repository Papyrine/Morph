namespace Morph;

/// <summary>
/// What a document's text is under its styles: the values of its <c>w:docDefaults</c>, or Word's own where it
/// has none, each named as <c>DocumentParser</c> keeps it.
/// </summary>
sealed record StyleDefaults(
    string FontFamily,
    double FontSizePoints,
    string ComplexScriptFont,
    double KerningMinPoints,
    DeclaredTypography Typography,
    string? ColorHex,
    DeclaredRunProperties? DeclaredRun,
    LanguageTags? Languages,
    string? EastAsiaFontFamily,
    string UnnamedEastAsiaFontFamily,
    double SpacingBeforePoints,
    double SpacingAfterPoints,
    double LeftIndentPoints,
    double RightIndentPoints,
    TextAlignment Alignment,
    EastAsianLayout EastAsianLayout,
    double LineSpacingMultiplier,
    double? DeclaredLineSpacingMultiplier)
{
    public double LineMultiplier => DeclaredLineSpacingMultiplier ?? LineSpacingMultiplier;

    /// <summary>
    /// What <paramref name="spacing"/> states, with these defaults where it states nothing and they are not
    /// <paramref name="document"/>'s.
    /// </summary>
    public StyleParagraphSpacing Under(StyleParagraphSpacing spacing, StyleDefaults document)
    {
        var states = spacing.LineSpacingRule != null || Same(LineMultiplier, document.LineMultiplier);
        return new()
        {
            SpacingBeforePoints = spacing.SpacingBeforePoints ?? Unlike(SpacingBeforePoints, document.SpacingBeforePoints),
            SpacingAfterPoints = spacing.SpacingAfterPoints ?? Unlike(SpacingAfterPoints, document.SpacingAfterPoints),
            LeftIndentPoints = spacing.LeftIndentPoints ?? Unlike(LeftIndentPoints, document.LeftIndentPoints),
            RightIndentPoints = spacing.RightIndentPoints ?? Unlike(RightIndentPoints, document.RightIndentPoints),
            Alignment = spacing.Alignment ?? (Alignment == document.Alignment ? null : Alignment),
            LineSpacingRule = states ? spacing.LineSpacingRule : LineSpacingRule.Auto,
            LineSpacingMultiplier = states ? spacing.LineSpacingMultiplier : LineMultiplier,
            LineSpacingPoints = states ? spacing.LineSpacingPoints : null
        };
    }

    /// <summary>The same for what a style states of its text.</summary>
    public DeclaredRunProperties Under(DeclaredRunProperties? run, StyleDefaults document) =>
        (run ?? new()) with
        {
            FontFamily = run?.FontFamily ?? (FontFamily == document.FontFamily ? null : FontFamily),
            FontSizePoints = run?.FontSizePoints ?? Unlike(FontSizePoints, document.FontSizePoints),
            ColorHex = run?.ColorHex ?? (ColorHex == document.ColorHex ? null : ColorHex)
        };

    /// <summary>
    /// What is left of a table style's run properties for text that stands on these defaults and not on
    /// <paramref name="document"/>'s: a file read in its own look, in a cell of the document, states what of
    /// its defaults differs and so has it from there.
    /// </summary>
    public DeclaredRunProperties? Within(DeclaredRunProperties? tableStyle, StyleDefaults document) =>
        tableStyle == null
            ? null
            : tableStyle with
            {
                FontFamily = FontFamily == document.FontFamily ? tableStyle.FontFamily : null,
                FontSizePoints = Same(FontSizePoints, document.FontSizePoints) ? tableStyle.FontSizePoints : null,
                ColorHex = ColorHex == document.ColorHex ? tableStyle.ColorHex : null
            };

    static double? Unlike(double value, double document) =>
        Same(value, document) ? null : value;

    static bool Same(double value, double document) =>
        Math.Abs(value - document) < 0.001;
}
