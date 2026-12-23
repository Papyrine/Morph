/// <summary>
/// Merged cells of a slide's table. A row writes an <c>a:tc</c> for every grid column, those a merge
/// covers included, and PowerPoint reads a cell's place among them as its column. Each rule was read
/// off PowerPoint 16's export of a probe (2026-12-24).
/// </summary>
public class SlideTableMergeTests
{
    // The cell after a merge stands in its own column, and the merge reaches over the cell it covers.
    [Test]
    public async Task A_horizontal_merge_covers_the_cells_after_it()
    {
        var table = Table(
            Cell("span", "gridSpan=\"2\"") + Cell("", "hMerge=\"1\"") + Cell("c"),
            Cell("a") + Cell("b") + Cell("c"));

        await Assert.That(table.Rows[0].Cells.Select(_ => (Text(_), _.Properties.GridSpan))).IsEquivalentTo([("span", 2), ("c", 1)]);
        await Assert.That(table.Rows[0].Cells.Select(_ => _.Properties.WidthPoints!.Value)).IsEquivalentTo([200d, 100d]);
        await Assert.That(table.Rows[1].Cells.Count).IsEqualTo(3);
    }

    // A merge over rows and columns: every row keeps the one cell that stands for it.
    [Test]
    public async Task A_block_merge_leaves_one_cell_in_each_row()
    {
        var table = Table(
            Cell("a") + Cell("block", "gridSpan=\"2\" rowSpan=\"2\"") + Cell("", "rowSpan=\"2\" hMerge=\"1\""),
            Cell("b") + Cell("", "gridSpan=\"2\" vMerge=\"1\"") + Cell("", "hMerge=\"1\" vMerge=\"1\""));

        await Assert.That(table.Rows[0].Cells.Select(_ => (_.Properties.GridSpan, _.Properties.VerticalMerge)))
            .IsEquivalentTo([(1, VerticalMergeType.None), (2, VerticalMergeType.Restart)]);
        await Assert.That(table.Rows[1].Cells.Select(_ => (_.Properties.GridSpan, _.Properties.VerticalMerge)))
            .IsEquivalentTo([(1, VerticalMergeType.None), (2, VerticalMergeType.Continue)]);
    }

    // A row short of the cells its merge covers: the second a:tc is still the second column, under the merge.
    [Test]
    public async Task A_cell_a_merge_covers_is_dropped_though_it_does_not_say_so()
    {
        var table = Table(
            Cell("span", "gridSpan=\"2\"") + Cell("c"),
            Cell("a") + Cell("b") + Cell("c"));

        await Assert.That(table.Rows[0].Cells.Select(Text)).IsEquivalentTo(["span"]);
    }

    // The merge's own borders are the ones its first cell declares: those of the cells it covers are not drawn.
    [Test]
    public async Task A_merge_takes_its_first_cells_borders()
    {
        const string red = """<a:lnB w="76200"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnB>""";
        const string blue = """<a:lnR w="76200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:lnR><a:lnB w="76200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:lnB>""";
        var table = Table(
            Cell("a", "rowSpan=\"2\"", red) + Cell("b") + Cell("c"),
            Cell("", "vMerge=\"1\"", blue) + Cell("b") + Cell("c"));
        var last = table.Rows[1].Cells[0].Properties.Borders!;

        await Assert.That(last.Bottom!.ColorHex).IsEqualTo("FF0000");
        await Assert.That(last.Right!.IsVisible).IsFalse();
    }

    static string Text(TableCell cell) => cell.Content.FirstParagraph().Runs.Text();

    static string Cell(string text, string attributes = "", string borders = "") =>
        $"<a:tc {attributes}><a:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>{text}</a:t></a:r></a:p></a:txBody><a:tcPr>{borders}</a:tcPr></a:tc>";

    static TableElement Table(params string[] rows)
    {
        // "No Style, No Grid": a table of no style is a grid
        var slide = TestDeck.Parse(TestDeck.Table("", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}", [100, 100, 100], rows));
        return (TableElement) ((FloatingTextBoxElement) slide.Single()).Content.Single();
    }
}
