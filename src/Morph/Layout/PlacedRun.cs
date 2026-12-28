/// <summary>
/// One run of text to paint on a <see cref="PlacedLine"/>: its <see cref="Text"/>, the
/// <see cref="RunProperties"/> a painter resolves for font, colour and decoration, its absolute
/// <see cref="X"/> (points from the page's left) and its <see cref="Width"/> (points). A mixed-format
/// line is several runs at their own X; a uniform line is one. The width spans the run's text so a
/// painter can stroke an underline or strike and fill a highlight across it.
/// A tab-leader filler carries an empty <see cref="Text"/> and a non-<c>None</c> <see cref="Leader"/>: the
/// painter fills its span with the leader (tiled dots/hyphens, or a baseline rule for underscore).
/// <see cref="BaselineShift"/> is how far ABOVE the line baseline this run's glyphs sit, in points — a
/// superscript's raise, a subscript's (negative) drop, zero for ordinary text (<see cref="VerticalRunPosition"/>).
/// <see cref="BorderInside"/> is set on a piece of a bordered run whose border takes no room of its own:
/// the line was not grown for it, and its rules are drawn inside the line box
/// (<see cref="BorderStroke.RunBorderReserves"/>).
/// <see cref="InkOnly"/> marks a copy drawn for an effect (<see cref="TextRelief"/>): it paints, but its
/// text is not the line's text, so a text layer or an index of the line's runs skips it.
/// <see cref="GlyphX"/>, when set, is where each character of <see cref="Text"/> starts, in points from
/// <see cref="X"/> — where Word's pen draws it (<c>CanonicalParagraphMeasurer.DrawAtWordPixels</c>), its
/// kerning and tracking already in it — one entry per UTF-16 index, the characters of one cluster sharing
/// their cluster's. A painter draws each glyph there rather than advancing by its own font library's
/// widths. A painter stretches a run of <c>w:w</c> about its start, so its places are given before that, to
/// be multiplied by <see cref="RunProperties.CharacterScalePercent"/>. Null where the run is drawn by its
/// advances.
/// <see cref="Glyphs"/>, when set, is the glyphs of the run's font the text is drawn by, where the features
/// the run asks for make any of them another than its character's own (<see cref="GlyphFeatures"/>): a
/// ligature, an old-style figure. A painter draws those rather than have its font library shape the text
/// (<see cref="DrawnGlyphs"/>). Null where each character is drawn by its own.
/// <see cref="FillBox"/> is what a run drawn in a gradient has the gradient run over; null for any other,
/// and for one placed where no line lays it (a comment's balloon), which is drawn in its one colour.
/// <see cref="Strike"/> is where the run's font has it struck through: how far over the run's baseline the top
/// of the rule is, and its thickness, in points (<c>CanonicalParagraphMeasurer.Strike</c>). Null for a run that
/// is not, and for one whose place is not known, which a painter strikes by the line's ascent.
/// </summary>
readonly record struct PlacedRun(float X, float Width, string Text, RunProperties Properties, TabLeader Leader = TabLeader.None, float BaselineShift = 0, bool BorderInside = false, bool InkOnly = false, IReadOnlyList<float>? GlyphX = null, FillBox? FillBox = null, IReadOnlyList<GlyphCluster>? Glyphs = null, (float Above, float Thickness)? Strike = null)
{
    /// <summary>
    /// The glyphs of a run that has some of its own (<see cref="Glyphs"/>), each where a painter draws it, in
    /// points from <see cref="X"/>: at Word's pen where the run has it (<see cref="GlyphX"/>), else at the
    /// font's own advances, kerned and tracked as the run was measured. Null for a run without any, and for
    /// one the painter draws in another font than <paramref name="metrics"/>, whose glyphs those are not:
    /// it draws the text.
    /// </summary>
    /// <param name="metrics">The run's font as the layout reads it.</param>
    /// <param name="fontWidthScale">The conversion's widening of every advance.</param>
    /// <param name="ownGlyph">The glyph the painter's font has for a character.</param>
    /// <param name="always">A run without any is drawn by its characters' own all the same.</param>
    public IReadOnlyList<(GlyphCluster Cluster, float X)>? DrawnGlyphs(FontMetrics? metrics, double fontWidthScale, Func<int, int> ownGlyph, bool always = false)
    {
        var text = Text;
        if (metrics == null ||
            (Glyphs ?? (always ? metrics.Glyphs(text) : null)) is not {Count: > 0} glyphs)
        {
            return null;
        }

        var positions = Positions(GlyphX, text);
        var kerning = positions == null ? CanonicalParagraphMeasurer.Kerning(metrics, Properties) : null;
        var pointsPerUnit = VerticalRunPosition.RenderSizePoints(Properties) * fontWidthScale / metrics.UnitsPerEm;
        var drawn = new (GlyphCluster, float)[glyphs.Count];
        var pen = 0d;
        for (var index = 0; index < glyphs.Count; index++)
        {
            var cluster = glyphs[index];
            var starts = cluster.Length > 0;
            if (starts)
            {
                var character = Rune.TryGetRuneAt(text, cluster.Start, out var rune) ? rune.Value : Rune.ReplacementChar.Value;
                if (ownGlyph(character) != metrics.GlyphId(character))
                {
                    return null;
                }
            }

            // A glyph after the first of a cluster (an accent over its letter) stands past the advance of
            // the one before it.
            if (positions != null &&
                starts &&
                (cluster.Start == 0 || positions[cluster.Start] != positions[cluster.Start - 1]))
            {
                pen = positions[cluster.Start];
            }

            drawn[index] = (cluster, (float) pen);
            pen += metrics.GlyphAdvanceUnits(cluster.Glyph) * pointsPerUnit;
            if (positions == null)
            {
                pen += Properties.CharacterSpacingPoints;
                if (index + 1 < glyphs.Count)
                {
                    pen += kerning?.KernUnits(cluster.Glyph, glyphs[index + 1].Glyph) * pointsPerUnit ?? 0;
                }
            }
        }

        return drawn;
    }

    /// <summary>
    /// The gradient the run's glyphs are filled with, where it stands on the page, in
    /// <paramref name="scale"/> units to the point; null for a run of one colour.
    /// </summary>
    /// <param name="baseline">The run's own baseline, its <see cref="BaselineShift"/> taken off the line's.</param>
    /// <param name="scale">How many units of the output a point is.</param>
    public PlacedGradient? Gradient(double baseline, double scale = 1)
    {
        if (Properties.Gradient is not { } gradient ||
            FillBox is not { } box)
        {
            return null;
        }

        return GradientPlacement.Of(
            gradient,
            (X + box.Left) * scale,
            (baseline - box.Above) * scale,
            box.Width * scale,
            box.Height * scale);
    }

    /// <summary>
    /// <see cref="Gradient"/> for a painter that has <c>w:w</c> stretch the run about its start, the gradient
    /// with it: the gradient that ends up standing where it should. A circle over stretched letters is as
    /// round as over any (Word 16, 2026-12-24).
    /// </summary>
    public PlacedGradient? StretchedGradient(double baseline, double scale = 1)
    {
        var gradient = Gradient(baseline, scale);
        if (Properties.CharacterScalePercent == 100)
        {
            return gradient;
        }

        return gradient?.Transformed(Matrix3x2.CreateScale((float) (100 / Properties.CharacterScalePercent), 1, new((float) (X * scale), 0)));
    }

    /// <summary>
    /// How far the run's text has drawn by the end of <paramref name="prefix"/>, a prefix of
    /// <see cref="Text"/>: read off <see cref="GlyphX"/> where the run has it, else <paramref name="measure"/>'s,
    /// either stretched by the run's <c>w:w</c>. What places an underline under some of the run's words.
    /// </summary>
    public float PrefixWidth(string prefix, Func<string, float> measure)
    {
        var stretch = (float) Properties.CharacterScalePercent / 100;
        if (GlyphX is not { } glyphX)
        {
            return measure(prefix) * stretch;
        }

        if (prefix.Length < glyphX.Count)
        {
            return glyphX[prefix.Length] * stretch;
        }

        return Width;
    }

    /// <summary>
    /// The positions a painter draws <paramref name="text"/> at: <paramref name="glyphX"/> when it holds
    /// one entry per character of the text, else null and the painter advances by its own widths.
    /// </summary>
    public static IReadOnlyList<float>? Positions(IReadOnlyList<float>? glyphX, string text)
    {
        if (glyphX != null && glyphX.Count == text.Length)
        {
            return glyphX;
        }

        return null;
    }

    /// <summary>
    /// The properties a painter makes a run's font from when it draws the run at Word's pen
    /// (<see cref="GlyphX"/>): the size Word draws its glyphs at, the em rounded to a whole pixel
    /// (<see cref="CanonicalTextMeasurer.DrawnEmPoints"/>). Only the font: where each glyph stands, the
    /// decorations and the bold simulation's stroke keep the size as written.
    /// </summary>
    public static RunProperties GlyphFont(RunProperties properties)
    {
        var size = VerticalRunPosition.RenderSizePoints(properties);
        if (size <= 0)
        {
            return properties;
        }

        var drawn = CanonicalTextMeasurer.DrawnEmPoints(size);
        if (Math.Abs(drawn - size) < 0.0001)
        {
            return properties;
        }

        return properties with
        {
            FontSizePoints = properties.FontSizePoints * drawn / size
        };
    }

    /// <summary>
    /// The end (exclusive) of the cluster that starts at <paramref name="start"/>: its first character
    /// (a surrogate pair whole) and every character after it drawn at the same place, such as a combining
    /// mark. A painter draws each cluster as one string at its position, so the mark stays on its letter.
    /// </summary>
    public static int ClusterEnd(IReadOnlyList<float> glyphX, string text, int start)
    {
        var end = start + (char.IsHighSurrogate(text[start]) && start + 1 < text.Length ? 2 : 1);
        while (end < text.Length &&
               glyphX[end] == glyphX[start])
        {
            end++;
        }

        return end;
    }
}
