/// <summary>
/// One table row placed on a page at an absolute position, in points from the page's top-left, carrying
/// its <see cref="Cells"/> (each with its box, shading, borders and laid-out content). The row is also
/// anchored back to its source <see cref="Table"/> and zero-based <see cref="RowIndex"/>. Rows do not
/// split: a row that will not fit in the space left moves whole to the next page. A row flagged
/// <see cref="IsRepeatedHeader"/> is a <c>w:tblHeader</c> row re-emitted at the top of a continuation
/// page, so it appears on more than one <see cref="LaidOutPage"/> for the same <see cref="RowIndex"/>.
/// </summary>
sealed record PlacedTableRow(
    float X,
    float Y,
    float Width,
    float Height,
    TableElement Table,
    int RowIndex,
    bool IsRepeatedHeader,
    IReadOnlyList<PlacedCell> Cells) :
    PlacedItem(X, Y, Width, Height)
{
    /// <summary>
    /// What shows round the cells' boxes where they stand apart, a box over the whole place of each cell in the
    /// row (<see cref="TableCellProperties.GapColorHex"/>): the painters lay them down before any cell.
    /// </summary>
    public IReadOnlyList<PlacedShading> Gaps { get; init; } = [];

    /// <summary>
    /// What the table was placed against, in points from the page's left: the column, the anchor or the
    /// cell's text its indent is measured from, or a centred or right-aligned table's own outer edge. Word
    /// puts this on a whole pixel and each vertical rule at its distance from it in whole pixels
    /// (<c>BorderStroke.CellEdgeLines</c>).
    /// </summary>
    public float GridOrigin { get; init; } = X;

    /// <summary>
    /// Whether the table is in a cell of another, where Word draws its first vertical rule a pixel further
    /// in than elsewhere (<c>BorderStroke.CellEdgeLines</c>).
    /// </summary>
    public bool InCell { get; init; }

    /// <summary>
    /// What fills a slide's table, on its first row, and those of its cells one colour does not
    /// (<see cref="TableCellProperties.Fill"/>), bottom first: the painters lay them down before any cell, as
    /// they do the cells of one colour (<see cref="ShadesFirst"/>).
    /// </summary>
    public IReadOnlyList<PlacedItem> Fills { get; init; } = [];

    /// <summary>
    /// Whether the painters lay down every cell's shading before any cell's content. A cell whose
    /// text spills over its neighbours (<see cref="PlacedCell.ClipSpillLeft"/> /
    /// <see cref="PlacedCell.ClipSpillRight"/>) is drawn over THEIR shading, as Excel draws
    /// overflowing text over the fill of the cells it crosses: back-to-school-planner's titles run
    /// over cells filled white by the workbook's Normal style, and painted cell by cell the next
    /// cell's white covered "Budget breakdown" from column C on. A slide's table does so too, whose
    /// edges stand half over the cell beside them and would lose that half to its shading. Elsewhere a
    /// row keeps the cell-by-cell order (shading, content, borders), which is Word's.
    /// </summary>
    public bool ShadesFirst =>
        Table.Properties.IsSlideTable ||
        Cells.Any(_ => _.ClipSpillLeft > 0 || _.ClipSpillRight > 0);
}
