/// <summary>
/// A word wider than the line is broken where it is full (<see cref="CanonicalParagraphMeasurer"/>): Chinese
/// and Japanese paragraphs are one such word from end to end, as is a long number or address.
/// </summary>
public class OverlongWordTests
{
    const float measure = 200;

    static ParagraphElement Paragraph(string text, string family = "Aptos", double tracking = 0) => new()
    {
        Runs =
        [
            new()
            {
                Text = text,
                Properties = new()
                {
                    FontFamily = family,
                    FontSizePoints = 11,
                    CharacterSpacingPoints = tracking
                }
            }
        ],
        Properties = new()
    };

    static IReadOnlyList<string> Lines(ParagraphElement paragraph) =>
        [.. LayoutTestFonts.Measurer.LayoutLineContents(paragraph, measure).Select(_ => string.Concat(_.Runs.Select(run => run.Text)))];

    static string Repeat(string text, int times) =>
        string.Concat(Enumerable.Repeat(text, times));

    // Each line holds the most of what is left that fits the measure, and divides no character as the reader
    // sees it: not a letter from its accent, nor an emoji's two halves.
    [Test]
    [Arguments("0123456789abcdef", "Aptos", 0)]
    [Arguments("WiMl.", "Times New Roman", 0.3)]
    [Arguments("Wij", "Calibri", -0.5)]
    [Arguments("日本語", "MS Gothic", 0)]
    [Arguments("ax\u0302\u0323b\U0001F600", "Calibri", 0)]
    public async Task Each_line_takes_the_most_that_fits(string pattern, string family, double tracking)
    {
        var text = Repeat(pattern, 100);
        var metrics = LayoutTestFonts.Resolve(family, false, false)!;

        var expected = new List<string>();
        var rest = text;
        while (rest.Length > 0)
        {
            var taken = 0;
            while (taken < rest.Length)
            {
                var next = taken + StringInfo.GetNextTextElementLength(rest.AsSpan(taken));
                var width = CanonicalTextMeasurer.MeasureWidthRawPoints(metrics, rest[..next], 11) + tracking * next;
                if (width > measure + 0.002)
                {
                    break;
                }

                taken = next;
            }

            expected.Add(rest[..taken]);
            rest = rest[taken..];
        }

        await Assert.That(expected.Count).IsGreaterThan(3);
        await Assert.That(Lines(Paragraph(text, family, tracking))).IsEquivalentTo(expected);
    }

    // Letters tracked closer than they are wide take the pen back: the i's undo what the W's overran, and the
    // line runs on to where the last of them fits.
    [Test]
    public async Task Tracking_that_draws_the_pen_back_fits_more_on_the_line()
    {
        var text = Repeat("W", 40) + Repeat("i", 100);

        await Assert.That(Lines(Paragraph(text, "Calibri", -4))).IsEquivalentTo([text]);
    }

    // Measured afresh for every length that might fit, twice the word took eight times the work.
    [Test]
    public async Task The_work_grows_as_the_word_does()
    {
        Allocated(1_000);
        var shorter = Allocated(2_000);
        var longer = Allocated(8_000);

        await Assert.That((double) longer / shorter).IsLessThan(6);

        static long Allocated(int length)
        {
            var paragraph = Paragraph(Repeat("0123456789abcdef", length / 16));
            var before = GC.GetAllocatedBytesForCurrentThread();
            new CanonicalParagraphMeasurer(LayoutTestFonts.Resolve).LayoutLines(paragraph, measure);
            return GC.GetAllocatedBytesForCurrentThread() - before;
        }
    }
}
