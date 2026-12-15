/// <summary>
/// A tab moves the pen, so the line breaker must count its advance when it fits words on a line.
/// Counting a tab as nought wide let a hanging first line like "2.1⇥Deze Overeenkomst …" run past the
/// measure by the tab's advance: a justified three-column contract (Arial 8pt, hanging 705 twips) had
/// its first lines standing some 25pt into the gap between the columns, where Word and LibreOffice
/// break them inside the column.
/// </summary>
public class TabAdvanceWrapTests
{
    static readonly CanonicalParagraphMeasurer measurer = LayoutTestFonts.Measurer;

    const double hanging = 35.25;

    static readonly RunProperties arial8 = new()
    {
        FontFamily = "Arial",
        FontSizePoints = 8
    };

    // "2.1", a w:tab, then the clause text, justified as in that contract
    static ParagraphElement Paragraph(string body) =>
        new()
        {
            Properties = new()
            {
                LeftIndentPoints = hanging,
                HangingIndentPoints = hanging,
                Alignment = TextAlignment.Justify
            },
            Runs =
            [
                new()
                {
                    Text = "2.1",
                    Properties = arial8
                },
                new()
                {
                    Text = "\t",
                    IsTab = true,
                    Properties = arial8
                },
                new()
                {
                    Text = body,
                    Properties = arial8
                }
            ]
        };

    [Test]
    public async Task A_tabbed_hanging_first_line_stays_within_the_measure()
    {
        // Across a range of column widths the first line's last word lands anywhere relative to the edge,
        // so some width puts it inside the tab's advance (Arial 8pt "2.1" ends ~11pt in, the tab goes on
        // to the hanging stop at 35.25pt) — where counting the tab as nought let it overflow.
        var body = string.Join(' ', Enumerable.Repeat("Deze Overeenkomst wordt aangegaan voor onbepaalde tijd", 4));
        var paragraph = Paragraph(body);
        var overflows = new List<string>();
        for (var columnWidth = 100f; columnWidth <= 220f; columnWidth += 1f)
        {
            var lines = measurer.LayoutLineContents(paragraph, columnWidth);
            for (var i = 0; i < lines.Count; i++)
            {
                // The first line starts in the hanging zone, at the column's edge; the others at the indent
                var measure = i == 0 ? columnWidth : columnWidth - (float) hanging;
                var end = lines[i].Runs.Max(run => run.X + run.Width);
                if (end > measure + 1f)
                {
                    overflows.Add($"{columnWidth}: line {i} ends at {end}");
                }
            }
        }

        await Assert.That(overflows).IsEmpty();
    }

    static readonly RunProperties arial12 = new()
    {
        FontFamily = "Arial",
        FontSizePoints = 12
    };

    static Run Text(string text) =>
        new()
        {
            Text = text,
            Properties = arial12
        };

    static Run Tab() =>
        new()
        {
            Text = "\t",
            IsTab = true,
            Properties = arial12
        };

    // Word-probed (COM, Word 16, modes 14 and 15, 2026-12-06): "Name⇥Value⇥word1 word2 …" in Arial 12, with a
    // right stop at 200pt and a left stop at 250pt, puts word5 at 394.2pt and word6 at 430.2pt, and wraps
    // after word6 on a 468pt measure (Letter) and after word5 on a 451.3pt one (A4). The right tab's advance
    // is not charged, but the left tab after it lands at 250pt wherever the pen was, so everything from
    // there on is.
    [Test]
    [Arguments(468f, "word6")]
    [Arguments(451.3f, "word5")]
    public async Task A_left_tab_after_a_right_tab_is_charged_from_its_stop(float measure, string lastWord)
    {
        var words = string.Join(' ', Enumerable.Range(1, 30).Select(_ => $"word{_}"));
        var paragraph = new ParagraphElement
        {
            Properties = new()
            {
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 200,
                        Alignment = TabAlignment.Right
                    },
                    new()
                    {
                        PositionPoints = 250
                    }
                ]
            },
            Runs = [Text("Name"), Tab(), Text("Value"), Tab(), Text(words)]
        };

        var lines = measurer.LayoutLineContents(paragraph, measure);
        var firstLine = string.Concat(lines[0].Runs.Select(_ => _.Text));
        await Assert.That(firstLine.TrimEnd()).EndsWith(lastWord);
        await Assert.That(lines[0].Runs.Max(_ => _.X + _.Width)).IsLessThanOrEqualTo(measure);
    }

    static readonly CanonicalParagraphMeasurer mode14 = new(
        LayoutTestFonts.Resolve,
        compatibility: new()
        {
            CompatibilityMode = 14
        });

    static ParagraphElement Glued(string after, double? leftStop) =>
        new()
        {
            Properties = new()
            {
                TabStops = leftStop is { } stop
                    ?
                    [
                        new()
                        {
                            PositionPoints = stop
                        }
                    ]
                    : []
            },
            Runs = [Text(string.Concat(Enumerable.Repeat("Name", 8))), Tab(), Text(after)]
        };

    static string Line(LaidOutLine line) =>
        string.Concat(line.Runs.Select(_ => _.Text)).Trim();

    // Word-probed (COM, Word 16, modes 14 and 15, 2026-12-15): "NameName…" (eight, 249.6pt), a tab and then
    // "M"s glued to both, in Arial 12 on a 468pt measure. Text that does not fit after the stop takes the tab
    // to the next line, where it stands at the stop (300pt) or the first default one (36pt).
    [Test]
    [Arguments(14, 300.0, 30, 300.0)]
    [Arguments(15, 300.0, 30, 300.0)]
    [Arguments(14, null, 30, 36.0)]
    [Arguments(15, null, 30, 36.0)]
    public async Task A_tab_whose_text_does_not_fit_goes_to_the_next_line(int mode, double? stop, int count, double textStart)
    {
        var lines = (mode == 14 ? mode14 : measurer).LayoutLineContents(Glued(new('M', count), stop), 468);

        await Assert.That(lines.Count).IsGreaterThanOrEqualTo(2);
        await Assert.That(Line(lines[0])).IsEqualTo(string.Concat(Enumerable.Repeat("Name", 8)));
        var text = lines[1].Runs.First(_ => _.Text.StartsWith('M'));
        await Assert.That(Math.Abs((double) text.X - textStart)).IsLessThanOrEqualTo(1.0);
    }

    // ...and text that fits keeps it on the line: 100pt and 160pt of "M" from 300pt.
    [Test]
    [Arguments(14, 10)]
    [Arguments(14, 16)]
    [Arguments(15, 10)]
    [Arguments(15, 16)]
    public async Task A_tab_whose_text_fits_stays_on_the_line(int mode, int count)
    {
        var lines = (mode == 14 ? mode14 : measurer).LayoutLineContents(Glued(new('M', count), 300), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        var text = lines[0].Runs.First(_ => _.Text.StartsWith('M'));
        await Assert.That(Math.Abs((double) text.X - 300)).IsLessThanOrEqualTo(1.0);
    }

    // Six words of "MMMMM" after the tab: the tab and the first three stay, from 300pt, and the last three
    // wrap (Word's last "M" at 146.4pt on the second line).
    [Test]
    [Arguments(14)]
    [Arguments(15)]
    public async Task Words_after_a_glued_tab_wrap_as_words(int mode)
    {
        var words = string.Join(' ', Enumerable.Repeat("MMMMM", 6));
        var lines = (mode == 14 ? mode14 : measurer).LayoutLineContents(Glued(words, 300), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(Line(lines[0])).EndsWith("MMMMM MMMMM MMMMM");
        await Assert.That(Line(lines[1])).IsEqualTo("MMMMM MMMMM MMMMM");
    }
}
