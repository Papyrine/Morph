using System.Numerics;

/// <summary>
/// What a run asks of its font's <c>GSUB</c> table: which ligatures, and which figures, stylistic set and
/// contextual alternates. Each comes from one feature of the font, and Word both lays the line out on and
/// draws the glyphs they make of the text (Word 16, 2026-12-24, glyph ids and advances read off its XPS and
/// the measure stepped 1.2pt at a time past twenty of them):
/// <list type="bullet">
/// <item><c>w14:ligatures</c> is <c>liga</c> for standard, <c>clig</c> for contextual, <c>hlig</c> for
/// historical (and not <c>hist</c>: Palatino Linotype keeps its round s) and <c>dlig</c> for discretional.
/// Tracked text has none of any kind, by 0.05pt of <c>w:spacing</c> as by a point; text stretched by
/// <c>w:w</c> keeps them.</item>
/// <item><c>w14:numForm</c> is <c>onum</c> or <c>lnum</c> and <c>w14:numSpacing</c> <c>pnum</c> or
/// <c>tnum</c>, tracked or not.</item>
/// <item><c>w14:stylisticSets</c> is <c>ss01</c> to <c>ss20</c>, where one set is on: with two or more on
/// Word draws none of them (Consolas, sets 4 and 5, and 6, 7 and 8).</item>
/// <item><c>w14:cntxtAlts</c> is <c>calt</c>, tracked or not, the ligatures some fonts make with it
/// included (Playfair Display's <c>-></c>).</item>
/// </list>
/// </summary>
readonly record struct GlyphFeatures(LigatureMode Ligatures, TypographicFeatures Typography)
{
    /// <summary>What a run of the document asks for.</summary>
    public static GlyphFeatures Of(RunProperties properties) =>
        new(
            properties.CharacterSpacingPoints == 0 ? properties.Ligatures : LigatureMode.None,
            properties.Typography & ~TypographicFeatures.Ligatures);

    /// <summary>The bit of <see cref="TypographicFeatures.StylisticSets"/> that is set <paramref name="number"/>, counted from 1.</summary>
    public static TypographicFeatures StylisticSet(int number) =>
        (TypographicFeatures) ((int) TypographicFeatures.ContextualAlternates << number);

    public bool IsNone => this == default;

    /// <summary>The tags of the font features that is, four characters each.</summary>
    public IEnumerable<string> Tags
    {
        get
        {
            foreach (var (kind, tag) in ligatureTags)
            {
                if (Ligatures.HasFlag(kind))
                {
                    yield return tag;
                }
            }

            foreach (var (feature, tag) in typographyTags)
            {
                if (Typography.HasFlag(feature))
                {
                    yield return tag;
                }
            }

            if (Set is { } set)
            {
                yield return $"ss{set:00}";
            }
        }
    }

    /// <summary>
    /// The features as CSS's <c>font-feature-settings</c> names them, less those a browser uses unasked:
    /// standard and contextual ligatures and contextual alternates. Empty for none.
    /// </summary>
    public string ToCss() =>
        IsNone ? "" : string.Join(", ", Tags.Where(_ => _ is not ("liga" or "clig" or "calt")).Select(_ => $"'{_}'"));

    // The one stylistic set that is on; none where several are.
    int? Set
    {
        get
        {
            var sets = (uint) (Typography & TypographicFeatures.StylisticSets);
            if (!BitOperations.IsPow2(sets))
            {
                return null;
            }

            return BitOperations.Log2(sets / (uint) TypographicFeatures.ContextualAlternates);
        }
    }

    static readonly (LigatureMode Kind, string Tag)[] ligatureTags =
    [
        (LigatureMode.Standard, "liga"),
        (LigatureMode.Contextual, "clig"),
        (LigatureMode.Historical, "hlig"),
        (LigatureMode.Discretional, "dlig")
    ];

    static readonly (TypographicFeatures Feature, string Tag)[] typographyTags =
    [
        (TypographicFeatures.OldStyleFigures, "onum"),
        (TypographicFeatures.LiningFigures, "lnum"),
        (TypographicFeatures.ProportionalFigures, "pnum"),
        (TypographicFeatures.TabularFigures, "tnum"),
        (TypographicFeatures.ContextualAlternates, "calt")
    ];
}
