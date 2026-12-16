/// <summary>
/// A bottom- or centre-aligned cell counts its last paragraph's space-after as content, an empty
/// paragraph's as well as one with text. Word-probed on <c>_probe_cellafter</c> (Word 16, 2026-12-16):
/// a 200pt row of 120pt cells, Arial 12 on single lines, read off Word's XPS. Bottom-aligned, text over
/// an empty paragraph with 48pt after stood 61.85pt above text alone (a 13.8pt line and the 48pt), as
/// text over a paragraph of text with 48pt after did; centred, half that, 30.63pt. Each test lays a row
/// out with the case beside text alone and compares the two.
/// </summary>
public class CellTrailingAfterTests
{
    static readonly PageSettings page = new()
    {
        WidthPoints = 400,
        HeightPoints = 600,
        MarginTop = 20,
        MarginBottom = 20,
        MarginLeft = 20,
        MarginRight = 20
    };

    [Test]
    public async Task Bottom_aligned_an_empty_last_paragraphs_after_lifts_the_text()
    {
        var (lifted, alone) = Baselines(true, P("A"), P("", 48));

        await Assert.That(alone - lifted).IsEqualTo(LineHeight() + 48f).Within(0.01f);
    }

    [Test]
    public async Task Bottom_aligned_a_last_paragraph_of_texts_after_lifts_the_text_alike()
    {
        var (lifted, alone) = Baselines(true, P("A"), P("t", 48));

        await Assert.That(alone - lifted).IsEqualTo(LineHeight() + 48f).Within(0.01f);
    }

    [Test]
    public async Task Centred_an_empty_last_paragraphs_after_lifts_the_text_half_as_far()
    {
        var (lifted, alone) = Baselines(false, P("A"), P("", 48));

        await Assert.That(alone - lifted).IsEqualTo((LineHeight() + 48f) / 2).Within(0.01f);
    }

    static float LineHeight()
    {
        var (lifted, alone) = Baselines(true, P("A"), P(""));
        return alone - lifted;
    }

    // The baseline of the case's first line and of "C" alone in the cell beside it.
    static (float Case, float Alone) Baselines(bool bottom, params ParagraphElement[] content)
    {
        var alignment = bottom ? CellVerticalAlignment.Bottom : CellVerticalAlignment.Center;
        var row = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                [
                    new TableElement
                    {
                        Rows =
                        [
                            new()
                            {
                                HeightPoints = 200,
                                Cells =
                                [
                                    Cell(alignment, content),
                                    Cell(alignment, [P("C")])
                                ]
                            }
                        ],
                        Properties = new()
                        {
                            GridColumnWidths = [120, 120],
                            IsAutoFit = false
                        }
                    }
                ],
                page)
            .Pages[0]
            .Items
            .OfType<PlacedTableRow>()
            .Single();
        return (Line(row.Cells[0], content[0].Runs[0].Text).Baseline, Line(row.Cells[1], "C").Baseline);
    }

    static PlacedLine Line(PlacedCell cell, string text) =>
        cell.Content.OfType<PlacedLine>().First(_ => _.Runs.Any(run => run.Text == text));

    static TableCell Cell(CellVerticalAlignment alignment, ParagraphElement[] content) => new()
    {
        Properties = new()
        {
            WidthPoints = 120,
            VerticalAlignment = alignment
        },
        Content = content
    };

    // Arial 12, the mark too, as in the probe: an empty paragraph's line is its mark's.
    static ParagraphElement P(string text, double after = 0) => new()
    {
        Runs = text.Length == 0
            ? []
            :
            [
                new()
                {
                    Text = text,
                    Properties = Arial()
                }
            ],
        Properties = new()
        {
            SpacingBeforePoints = 0,
            SpacingAfterPoints = after,
            ParagraphMarkRunProperties = Arial()
        }
    };

    static RunProperties Arial() => new()
    {
        FontFamily = "Arial",
        FontSizePoints = 12
    };
}
