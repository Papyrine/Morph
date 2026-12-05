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
}
