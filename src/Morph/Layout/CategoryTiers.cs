/// <summary>
/// The outer levels of a chart's categories, each in a tier of its own past the names of the level before it. Read
/// off PowerPoint 16 (2026-12-25) on 128 charts of two to five levels, over and under columns and beside bars, at 12
/// to 36pt. A name stands in the middle of its categories and wraps in what these have of the axis; the tier is as
/// deep as its longest name with the gap an axis's own labels have, and lines part its groups.
/// </summary>
sealed class CategoryTiers(CanonicalParagraphMeasurer measurer, IReadOnlyList<IReadOnlyList<ChartCategoryGroup>> levels, int categoryCount, bool upright, ChartTextStyle style, float line, float gap, float shrunk)
{
    /// <summary>How far from the chart's edge the outmost ends.</summary>
    public const float Edge = 5f;

    readonly LabelSetter setter = new(measurer, style, line);
    readonly List<CategoryTier> tiers = [];

    /// <summary>There are levels to be drawn.</summary>
    public bool Any => levels.Count > 0;

    /// <summary>The tiers from the axis out.</summary>
    public IReadOnlyList<CategoryTier> Drawn => tiers;

    /// <summary>How far out they all reach from the end of the innermost level's names.</summary>
    public float Depth => tiers.Sum(_ => _.Depth);

    // What is past a tier's names, whose gap is at the axis's side of them: 0.3pt under an axis and 0.8 beside one
    float Past => (upright ? 0.8f : 0.3f) * shrunk;

    /// <summary>
    /// Settles the tiers with a <paramref name="band"/> of the axis to each category, no name of theirs more than
    /// half of the <paramref name="chart"/> deep and all of them no deeper than <paramref name="room"/>, which takes
    /// the outmost off a chart with more levels than it has room for.
    /// </summary>
    public void Fit(float band, float chart, float room)
    {
        tiers.Clear();
        var most = Math.Max(1, (int) (upright ? chart / 2 / line - 1 : (chart / 2 - gap) / line));
        foreach (var level in levels)
        {
            var bounds = level
                .Select(_ => _.Start)
                .Prepend(0)
                .Append(categoryCount)
                .Distinct()
                .ToList();
            var labels = new List<(SideLabel Label, double Middle)>();
            for (var i = 0; i < level.Count; i++)
            {
                var (start, text) = level[i];
                var end = i + 1 < level.Count ? level[i + 1].Start : categoryCount;
                var width = Math.Max((end - start) * band, line);

                // Under an axis a word longer than its categories is kept whole, and beside one it is broken
                labels.Add((setter.Set(start, text, upright ? width : Math.Max(width, setter.LongestWord(text)), most), (start + end) / 2d));
            }

            var tier = new CategoryTier(labels.Max(_ => _.Label.Height) + gap + Past, labels, bounds);
            if (tiers.Count > 0 &&
                Depth + tier.Depth > room)
            {
                return;
            }

            tiers.Add(tier);
        }
    }

    /// <summary>
    /// How far out the names of the innermost level reach, <paramref name="across"/>, with the line that parts them
    /// drawn as far as their own tier goes.
    /// </summary>
    public float Inner(float across) =>
        tiers.Count > 0 && across > 0 ? across + Past : across;
}
