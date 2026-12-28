/// <summary>
/// A chart in a Word document is a drawing, and its text is not on the pixels the page's own lines are drawn on
/// (<see cref="WordPixel"/>, 0.6pt apart): rounded to them, chart_column_line's title stood 0.6pt to the right of
/// where Word draws it.
/// </summary>
public class WordChartTextTests
{
    [Test]
    [Arguments(72)]
    [Arguments(72.15)]
    [Arguments(72.3)]
    [Arguments(72.45)]
    [Arguments(72.75)]
    public async Task ATitle_IsInTheMiddleOfItsChart_WhereverThatStands(double left)
    {
        var text = new ChartTextStyle("Calibri", 14, "000000", true, false);
        var chart = new FloatingChartElement
        {
            Chart = new()
            {
                Kind = ChartKind.Pie,
                Title = new("Quarterly Sales", text),
                Categories = ["One", "Two"],
                Series =
                [
                    new()
                    {
                        Values = [2, 1],
                        Fill = new("4472C4")
                    }
                ],
                ListsPoints = true,
                Text = text
            },
            WidthPoints = 300,
            HeightPoints = 200,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = left
        };
        var line = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout([chart], new())
            .Pages[0]
            .Items
            .OfType<PlacedLine>()
            .Single(_ => _.Runs.Count > 0);

        var run = line.Runs[0];
        await Assert.That(run.X + line.Width / 2).IsEqualTo((float) (left + 150)).Within(0.05f);
    }

    /// <summary>
    /// Where each glyph starts, in pixels of 0.6pt from the start of its text, as Word 16's XPS has it
    /// (2026-12-28): along an axis and in the legend on the pixel nearest to its place by the font's own
    /// advances, and in a data label where the pen of the page's lines comes to.
    /// </summary>
    [Test]
    [Arguments("South", 10, "0 8 16 25 31")]
    [Arguments("Visitors", 10, "0 9 13 20 24 29 38 44")]
    [Arguments("100", 9, "0 8 15")]
    [Arguments("42", 9, "0 7")]
    public async Task EachGlyph_StandsWhereWordDrawsIt(string text, double size, string pixels)
    {
        var small = new ChartTextStyle("Calibri", 9, "000000", false, false);
        var chart = new FloatingChartElement
        {
            Chart = new()
            {
                Kind = ChartKind.Bar,
                Categories = ["One", "Two"],
                Series =
                [
                    new()
                    {
                        Name = "South",
                        Values = [42, 90],
                        Fill = new("4472C4"),
                        Labels = new()
                        {
                            ShowValue = true,
                            Text = small
                        }
                    },
                    new()
                    {
                        Name = "Visitors",
                        Values = [30, 95],
                        Fill = new("ED7D31")
                    }
                ],
                Legend = new(ChartLegendPosition.Right, null, small with
                {
                    SizePoints = 10
                }),
                CategoryAxis = new()
                {
                    Text = small
                },
                ValueAxis = new()
                {
                    Text = small
                },
                Text = small
            },
            WidthPoints = 400,
            HeightPoints = 260,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page
        };

        var run = new Fragmenter(LayoutTestFonts.Measurer)
            .Layout([chart], new())
            .Pages[0]
            .Items
            .OfType<PlacedLine>()
            .SelectMany(_ => _.Runs)
            .Single(_ => _.Text == text);

        await Assert.That(run.Properties.FontSizePoints).IsEqualTo(size);
        await Assert.That(string.Join(' ', run.GlyphX!.Select(_ => Math.Round(_ / 0.6, 2)))).IsEqualTo(pixels);
    }
}
