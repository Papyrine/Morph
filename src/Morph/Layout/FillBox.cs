/// <summary>
/// The box a run's gradient runs over (<see cref="RunProperties.Gradient"/>), from the run's own start and
/// baseline so that it moves with its line.
/// </summary>
/// <remarks>
/// Read off the brushes of Word 16's XPS (2026-12-24: 72pt and 36pt Arial in nine angles and paths, in
/// compatibility modes 12, 14 and 15 alike). The box is as wide as the text of one formatting on one line, a
/// tab, its leader and the space a wrap leaves at the end included: eight H's in 72pt Arial run over the
/// 417.6pt their pens span, not over each letter, the line or the paragraph. Text formatted otherwise beside
/// it starts afresh, and so does each line. It is as tall as the font's own line box at the text's own size,
/// 82.8pt for 72pt Arial and 41.4pt for 36pt on the same line, about its own baseline.
/// </remarks>
/// <param name="Left">Where the box starts from the run's <see cref="PlacedRun.X"/>: zero, or less for a later piece.</param>
/// <param name="Above">How far the box's top is above the run's baseline.</param>
/// <param name="Width">The box's width.</param>
/// <param name="Height">The box's height.</param>
readonly record struct FillBox(float Left, float Above, float Width, float Height)
{
    /// <summary>Gives each run of a line that is drawn in a gradient the box the gradient runs over.</summary>
    /// <param name="runs">The line's runs, left to right.</param>
    /// <param name="fontBox">How far a run's font reaches above its baseline, and how tall its line box is.</param>
    public static void Lay(List<PlacedRun> runs, Func<RunProperties, (float Ascent, float Height)> fontBox)
    {
        var start = 0;
        while (start < runs.Count)
        {
            var end = start + 1;
            if (runs[start].Properties.Gradient != null)
            {
                var largest = runs[start].Properties;
                while (end < runs.Count &&
                       GoesOn(largest, runs[end].Properties))
                {
                    if (runs[end].Properties.FontSizePoints > largest.FontSizePoints)
                    {
                        largest = runs[end].Properties;
                    }

                    end++;
                }

                var left = runs[start].X;
                var width = runs[end - 1].X + runs[end - 1].Width - left;
                var (above, height) = Tall(largest, fontBox(largest));
                for (var index = start; index < end; index++)
                {
                    runs[index] = runs[index] with
                    {
                        FillBox = new(left - runs[index].X, above, width, height)
                    };
                }
            }

            start = end;
        }
    }

    // Text w:position raises takes its raise into its own box a second time, and Word keeps no less than
    // nothing under the baseline: 36pt Arial raised 6 and 12pt runs from 39.7 and 45.9pt above its raised
    // baseline to 1.7pt and 0 below it, and lowered 6 and 18pt from 27.7 and 15.8 to 13.7 and 25.6
    static (float Above, float Height) Tall(RunProperties properties, (float Ascent, float Height) font)
    {
        var raise = (float) properties.BaselineShiftPoints;
        return (font.Ascent + raise, font.Ascent + raise + Math.Max(0, font.Height - font.Ascent - raise));
    }

    // Runs of one formatting, and the pieces small capitals are set in, which differ in size alone
    static bool GoesOn(RunProperties run, RunProperties next)
    {
        if (ReferenceEquals(run, next))
        {
            return true;
        }

        return (run.FontSizePoints == next.FontSizePoints ||
                SmallCapsExpander.SmallSize(run.FontSizePoints) == next.FontSizePoints ||
                SmallCapsExpander.SmallSize(next.FontSizePoints) == run.FontSizePoints) &&
               run with
               {
                   FontSizePoints = next.FontSizePoints
               } == next;
    }
}
