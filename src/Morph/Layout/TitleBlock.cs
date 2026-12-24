/// <summary>
/// A chart's or an axis's title in the lines it goes in, and the box it takes. PowerPoint 16 wraps one at eight
/// tenths of the chart, along the way it reads, and ends it with an ellipsis where it is deeper than its share
/// of the chart the other way; its box is 2.9pt wider than its text at each end and 1.45pt taller at each side,
/// and is what a turned title turns. Read off its PDFs of 91 charts (2026-12-24), at 10 to 48pt and turned by
/// 0, 30 and 90 degrees, and Word 16's of 38 of them, which are the same.
/// </summary>
readonly record struct TitleBlock(IReadOnlyList<ChartTextRun> Runs, TextAlignment Alignment, double Rotation, float Width, float Height, float Across, float Down)
{
    /// <summary>
    /// How far past its box's middle the text's own is, along its line: one cut short is placed as it would be
    /// without its ellipsis, which hangs over the end of the one line there is.
    /// </summary>
    public float Hang { get; init; }

    /// <summary>Its box along its lines, before it is turned.</summary>
    public required float Along { get; init; }

    /// <summary>Its box across its lines, before it is turned.</summary>
    public required float Deep { get; init; }

    /// <summary>From the chart's edge to a title's box.</summary>
    public const float Edge = 5.95f;

    /// <summary>What a title takes off its chart besides its box.</summary>
    public const float Margins = 6.1f;

    const float insetAlong = 2.9f;
    const float insetAcross = 1.45f;

    public static TitleBlock Of(CanonicalParagraphMeasurer measurer, ChartText title, double rotation, float along, float most, float shrunk)
    {
        // Its lines leave its box's insets free, all but the ellipsis of one cut short
        var box = Math.Max(along, 1);
        along = Math.Max(along - 2 * insetAlong * shrunk, 1);
        most -= 2 * insetAcross * shrunk;
        var runs = title.Runs;
        if (!Fits(runs, along))
        {
            runs = ChartTextCut.Shortened(measurer, runs, along, _ => Fits(_, along), _ => Fits(_, along) || Fits(_, box));
            if (!Fits(runs, along))
            {
                along = box;
            }
        }

        var width = Width(runs);
        var height = Lines(runs, along).Sum(_ => _.Height);
        var held = ReferenceEquals(runs, title.Runs) ? width : Math.Min(width, Width(ChartTextCut.Unended(runs)));
        var (sine, cosine) = ((float, float)) Math.SinCos(rotation * Math.PI / 180);
        var (boxAlong, boxAcross) = (held + 2 * insetAlong * shrunk, height + 2 * insetAcross * shrunk);
        return new(
            runs,
            title.Alignment,
            rotation,
            // A box a little wider than its longest line breaks the text no differently
            Math.Min(along, width + 0.5f),
            height,
            boxAlong * Math.Abs(cosine) + boxAcross * Math.Abs(sine),
            boxAlong * Math.Abs(sine) + boxAcross * Math.Abs(cosine))
        {
            Hang = (width - held) / 2,
            Along = boxAlong,
            Deep = boxAcross
        };

        float Width(IReadOnlyList<ChartTextRun> part) =>
            measurer.MeasureParagraphNaturalWidth(ChartComposer.Paragraph(part, title.Alignment), along);

        IReadOnlyList<MeasuredLine> Lines(IReadOnlyList<ChartTextRun> part, float room) =>
            measurer.LayoutLines(ChartComposer.Paragraph(part, title.Alignment), room);

        bool Fits(IReadOnlyList<ChartTextRun> part, float room)
        {
            var lines = Lines(part, room);
            return lines.Count <= 1 || lines.Sum(_ => _.Height) <= most;
        }
    }
}
