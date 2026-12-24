using static PixelProbe;

/// <summary>
/// A table of a percentage width whose columns add up to more or less than it (<c>TableLayout.NarrowColumns</c>,
/// <c>FitColumns</c>). Every expected number is a pixel of Word's 120-dpi grid read off its XPS of the same
/// table (2026-12-24, <c>_probe_cells5</c> to <c>_probe_cells7</c>), on a text column of pixels 120 to 900.
/// </summary>
public class PercentageTableWidthTests
{
    /// <summary>In mode 15 the percentage is of the column less half the rule at either end.</summary>
    [Test]
    [Arguments(5000, 4, new[] {119d, 509, 899})]
    [Arguments(5000, 24, new[] {120d, 507, 895})]
    [Arguments(4000, 24, new[] {120d, 430, 740})]
    [Arguments(1250, 24, new[] {120d, 216, 313})]
    public async Task Mode15_LeavesRoomForTheRules(int percent, int border, double[] rules)
    {
        foreach (var column in new[] {1000, 4680, 6000})
        {
            await Assert.That(Rules(15, Table(border, width: Percent(percent), columns: [column, column]))).IsEquivalentTo(rules);
        }
    }

    /// <summary>
    /// Columns that come to more than the percentage give in proportion to their room above their cells'
    /// margins and a point, whatever their text: 100 + 500pt at a sixth of the measure.
    /// </summary>
    [Test]
    [Arguments(800, 0, 0, 148, 243)]
    [Arguments(1250, 0, 0, 159, 313)]
    [Arguments(2500, 0, 0, 189, 505)]
    [Arguments(800, 108, 108, 153, 243)]
    [Arguments(1250, 108, 108, 163, 313)]
    [Arguments(2500, 108, 108, 193, 505)]
    [Arguments(800, 108, 500, 175, 243)]
    [Arguments(1250, 108, 500, 184, 313)]
    [Arguments(2500, 108, 500, 208, 505)]
    [Arguments(1250, 400, 400, 195, 313)]
    [Arguments(2500, 400, 400, 217, 505)]
    public async Task AFixedTable_NarrowsToItsMargins(int percent, int left, int right, double second, double last)
    {
        var table = Table(48, width: Percent(percent), columns: [2000, 10000], margins: (left, right));

        await Assert.That(Rules(15, table)).IsEquivalentTo([120, second, last]);
    }

    /// <summary>What shrinks is what the cells state, and the grid's columns only where they state nothing.</summary>
    [Test]
    [Arguments(null, 233)]
    [Arguments("""<w:tcW w:w="0" w:type="auto"/>""", 233)]
    public async Task AFixedTable_TakesItsGridOnlyWithoutCellWidths(string? cellWidth, double second)
    {
        var table = Table(width: Percent(2500), columns: [3000, 9000], cellWidth: cellWidth);
        await Assert.That(Texts(15, table)).IsEquivalentTo([129, second]);

        // The same with the grid's columns the other way round, which moves the unstated table only
        var turned = table.Replace(
            """<w:gridCol w:w="3000"/><w:gridCol w:w="9000"/>""",
            """<w:gridCol w:w="9000"/><w:gridCol w:w="3000"/>""");
        var moved = Texts(15, turned)[1];
        await Assert.That(moved == second).IsEqualTo(cellWidth == null);
    }

    /// <summary>An automatic table narrows to its longest words instead: "H" is wider than a point.</summary>
    [Test]
    public async Task AnAutomaticTable_NarrowsToItsWords()
    {
        var narrow = Texts(15, Table(width: Percent(1250), columns: [3000, 9000]))[1];
        var words = Texts(15, Table(width: Percent(1250), columns: [3000, 9000], layout: ""))[1];

        await Assert.That(narrow).IsEqualTo(186);
        // Word's own was 190, in a face whose H is a little narrower
        await Assert.That(words).IsBetween(189, 193);
    }

    /// <summary>
    /// A grid is whole twips and its percentage is not: agendas-minutes/17's columns come to 9991 where 95.04% of
    /// 10512 is 9990.6. Unscaled, the second one's text is at an exact half pixel, which goes up; Word's goes down.
    /// The document's own numbers, with its 72 pixels of margin at 24.
    /// </summary>
    [Test]
    [Arguments("")]
    [Arguments("<w:tblLayout w:type=\"fixed\"/>")]
    public async Task AGridATwipOverItsPercentage_IsScaledToo(string layout)
    {
        var table = Table(width: Percent(4752), columns: [3330, 3330, 3331], margins: (288, 0), layout: layout);

        await Assert.That(Texts(15, table, margin: 288)[1]).IsEqualTo(325);
    }

    /// <summary>Text and rules of a table wider than the column by its own percentage run past it.</summary>
    [Test]
    public async Task MoreThanTheWhole_IsKept() =>
        await Assert.That(Texts(15, Table(width: Percent(6000), columns: [3000, 9000]))).IsEquivalentTo([129d, 364d]);
}
