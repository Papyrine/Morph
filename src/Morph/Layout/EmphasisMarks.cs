/// <summary>
/// The marks of <c>w:em</c>, as a run of their own beside the run they belong to. Read off Word 16's XPS
/// (2026-12-24, 8 to 48pt in Arial, MS Gothic, Meiryo and five more, in compatibility modes 12, 14 and 15
/// alike):
/// <list type="bullet">
/// <item><b>Which</b>: Word takes a glyph of one font for each kind, whatever font the text is in: the full
/// stop and the comma of MS Mincho for a dot and a comma, Batang's ring for a circle, SimSun's full stop for
/// a dot under. The embedded <see cref="SymbolFonts.Fallback"/> face has shapes of its own in their place and
/// at their size (<c>tools/add-emphasis-glyphs.py</c>), so a mark needs none of those fonts. No character
/// leads to them there, and they are drawn by glyph id (<see cref="PlacedRun.Glyphs"/>).</item>
/// <item><b>Size</b>: the text's own, a small capital's smaller one included, and 0.6 of the declared size
/// over a superscript or a subscript, which itself is drawn at 0.65.</item>
/// <item><b>Place</b>: a dot or a comma stands on a line one em above the run's baseline, a circle on one
/// 0.29em above, and a dot under on one 0.3875em below, whatever the font, and moves with a raised or
/// lowered run. Its glyph is centred on the character's advance, tracking included, to the whole pixel
/// before, both of them stretched by <c>w:w</c>.</item>
/// <item><b>On what</b>: every character that shows, punctuation, figures and bullets included, one mark for
/// a letter with its accents, a ligature or an emoji. None on a space of any kind or a tab, nor on the five
/// characters Word shows those and its other formatting marks by (<see cref="unmarked"/>: 574 characters
/// asked for in MS Gothic and in Arial, and these the only ones without).</item>
/// <item><b>Look</b>: the run's colour, gradient, shadow, outline and relief, and its <c>w:w</c>, but neither
/// bold nor italic, underlined nor struck.</item>
/// </list>
/// What they add to the line is <c>CanonicalParagraphMeasurer.EmphasisGrown</c>'s to say.
/// </summary>
static class EmphasisMarks
{
    const double pixel = 72 / CanonicalTextMeasurer.ReferenceDpi;
    const double raisedScale = 0.6;
    const string unmarked = "\u00A4\u00AC\u00B0\u00B6\u00B7";

    // Character is what Word's own mark is, for whoever reads the text of a PDF. Width and Rise are in em; the
    // ring's width is a whole number of pixels, as the rest are not (13 to 80px em, 2026-12-24).
    readonly record struct Shape(ushort Glyph, char Character, double Width, float Rise);

    static Shape? ShapeOf(EmphasisMark mark) =>
        mark switch
        {
            EmphasisMark.Dot => new(16, '\uFF0E', 1 / 3.0, 1),
            EmphasisMark.Comma => new(17, '\u3001', 1 / 3.0, 1),
            EmphasisMark.Circle => new(18, '\u02DA', 0.3125, 0.29f),
            EmphasisMark.UnderDot => new(19, '\uFF0E', 0.4, -0.3875f),
            _ => null
        };

    /// <summary>Whether a mark stands over its character or under it.</summary>
    public static (bool Above, bool Below) Sides(EmphasisMark mark) =>
        (mark is EmphasisMark.Dot or EmphasisMark.Comma or EmphasisMark.Circle, mark == EmphasisMark.UnderDot);

    /// <summary>The marks of a run, or null for one that has none.</summary>
    /// <param name="run">The run, placed.</param>
    /// <param name="characterX">Where each of its characters starts, as <see cref="PlacedRun.GlyphX"/> says it.</param>
    public static PlacedRun? Draw(PlacedRun run, IReadOnlyList<float> characterX)
    {
        var properties = run.Properties;
        if (ShapeOf(properties.EmphasisMark) is not { } shape)
        {
            return null;
        }

        var size = properties.VerticalAlignment == VerticalRunAlignment.Baseline
            ? properties.FontSizePoints
            : properties.FontSizePoints * raisedScale;
        var em = (float) (CanonicalTextMeasurer.DrawnPixels(size) * pixel);
        var width = shape.Width * em / pixel;
        if (properties.EmphasisMark == EmphasisMark.Circle)
        {
            width = Math.Floor(width + 0.5);
        }

        var text = run.Text;
        var stretch = properties.CharacterScalePercent / 100d;
        var end = (float) (run.Width / stretch);
        var positions = new List<float>(text.Length);
        var glyphs = new List<GlyphCluster>(text.Length);
        var index = 0;
        while (index < text.Length)
        {
            var next = PlacedRun.ClusterEnd(characterX, text, index);
            if (Shows(text.AsSpan(index, next - index)))
            {
                var advance = (next < text.Length ? characterX[next] : end) - characterX[index];
                var inset = Math.Truncate(Math.Round((advance / pixel - width) * stretch / 2, 3)) * pixel / stretch;
                glyphs.Add(new(shape.Glyph, positions.Count, 1));
                positions.Add((float) (characterX[index] + inset));
            }

            index = next;
        }

        if (positions.Count == 0)
        {
            return null;
        }

        return run with
        {
            Text = new(shape.Character, positions.Count),
            GlyphX = positions,
            Glyphs = glyphs,
            BaselineShift = run.BaselineShift + shape.Rise * em,
            FillBox = run.FillBox is { } box
                ? box with
                {
                    Above = box.Above - shape.Rise * em
                }
                : null,
            InkOnly = true,
            Properties = properties with
            {
                EmphasisMark = EmphasisMark.None,
                FontFamily = SymbolFonts.Fallback,
                Borrower = null,
                FontSizePoints = size,
                Bold = false,
                Italic = false,
                SyntheticBold = SyntheticBold.None,
                VerticalAlignment = VerticalRunAlignment.Baseline,
                BaselineOffset = null,
                CharacterSpacingPoints = 0,
                KerningMinFontSizePoints = 0,
                Ligatures = LigatureMode.None,
                Typography = TypographicFeatures.None,
                Underline = false,
                Strikethrough = false,
                DoubleStrikethrough = false,
                BackgroundColorHex = null,
                Border = null
            }
        };
    }

    static bool Shows(CharSpan characters)
    {
        if (unmarked.Contains(characters[0]))
        {
            return false;
        }

        foreach (var rune in characters.EnumerateRunes())
        {
            if (!Rune.IsWhiteSpace(rune) &&
                Rune.GetUnicodeCategory(rune) is not (UnicodeCategory.Control or UnicodeCategory.Format))
            {
                return true;
            }
        }

        return false;
    }
}
