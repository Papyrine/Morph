/// <summary>
/// Cuts a chart's text to the lines there is room for and ends it with an ellipsis: over its last characters
/// where the word is one that was broken, and after its last whole word otherwise. Where a title or a legend's
/// entry has no room for the ellipsis there it goes a word further back, and a data label a character further
/// (PowerPoint 16, 2026-12-24).
/// </summary>
static class ChartTextCut
{
    // Enough to be worth a try before the first word that does not fit is looked for
    const int firstTry = 64;

    public static IReadOnlyList<ChartTextRun> Shortened(
        CanonicalParagraphMeasurer measurer,
        IReadOnlyList<ChartTextRun> runs,
        float width,
        Func<IReadOnlyList<ChartTextRun>, bool> fits,
        Func<IReadOnlyList<ChartTextRun>, bool>? endedFits = null,
        bool backByWords = true)
    {
        var text = string.Concat(runs.Select(_ => _.Text));

        // What fits is found from its start: a text can be a million times longer than its room
        var end = Math.Min(firstTry, text.Length);
        while (end < text.Length &&
               fits(Cut(runs, end)))
        {
            end = Math.Min(end * 2, text.Length);
        }

        var least = Math.Min(1, end);
        while (least < end)
        {
            var middle = least + (end - least + 1) / 2;
            if (fits(Cut(runs, middle)))
            {
                least = middle;
            }
            else
            {
                end = middle - 1;
            }
        }

        end = Whole(end);
        while (true)
        {
            if (end > 1 &&
                char.IsHighSurrogate(text[end - 1]))
            {
                end--;
            }

            var cut = Cut(runs, text.AsSpan(0, end).TrimEnd().Length, ending: "…");
            if (end <= 1 || (endedFits ?? fits)(cut))
            {
                return cut;
            }

            end = backByWords ? Whole(end - 1) : end - 1;
        }

        // Where a word that goes in one line is cut, the end of the one before it
        int Whole(int at)
        {
            if (at >= text.Length ||
                char.IsWhiteSpace(text[at]))
            {
                return at;
            }

            var start = text.LastIndexOfAny([' ', '\n'], at - 1) + 1;
            var next = text.IndexOfAny([' ', '\n'], at);
            return start > 0 &&
                   (Width(Cut(runs, next < 0 ? text.Length : next, start)) <= width ||
                    Lines(Cut(runs, start)) >= Lines(Cut(runs, at)))
                ? start
                : at;
        }

        float Width(IReadOnlyList<ChartTextRun> part) =>
            measurer.MeasureParagraphNaturalWidth(ChartComposer.Paragraph(part, TextAlignment.Left), 10000);

        int Lines(IReadOnlyList<ChartTextRun> part) =>
            measurer.LayoutLines(ChartComposer.Paragraph(part, TextAlignment.Left), width).Count;
    }

    /// <summary>What was cut short, without the ellipsis it was given.</summary>
    public static IReadOnlyList<ChartTextRun> Unended(IReadOnlyList<ChartTextRun> cut) =>
        [.. cut.SkipLast(1), cut[^1] with { Text = cut[^1].Text[..^1] }];

    // The characters of the runs from one to before another, and what is written after them
    static List<ChartTextRun> Cut(IReadOnlyList<ChartTextRun> runs, int end, int start = 0, string ending = "")
    {
        var cut = new List<ChartTextRun>();
        var at = 0;
        foreach (var run in runs)
        {
            var from = Math.Max(start - at, 0);
            var to = Math.Min(end - at, run.Text.Length);
            if (from < to)
            {
                cut.Add(run with
                {
                    Text = run.Text[from..to]
                });
            }

            at += run.Text.Length;
            if (at >= end)
            {
                break;
            }
        }

        if (ending.Length > 0)
        {
            var last = cut.Count > 0
                ? cut[^1]
                : runs[0] with
                {
                    Text = ""
                };
            if (cut.Count > 0)
            {
                cut.RemoveAt(cut.Count - 1);
            }

            cut.Add(last with
            {
                Text = last.Text + ending
            });
        }

        return cut;
    }
}
