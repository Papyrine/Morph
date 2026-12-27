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
}
