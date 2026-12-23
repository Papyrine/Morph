using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A sheet's column and row extents in points, so cell positions can be resolved the same way twice:
/// once to build the grid, and once to place the drawings anchored to it.
///
/// A drawing anchors to cells rather than to the page — <c>from</c> column 1 offset 6350 EMU — so
/// turning that into a rectangle needs exactly the widths and heights the grid was built from. Any
/// disagreement puts the artwork somewhere the cells are not.
/// </summary>
sealed class SheetGeometry
{
    readonly SheetRange range;
    readonly double[] columnWidths;
    readonly SheetRows rows;
    readonly IReadOnlyList<int> above;

    /// <remarks>
    /// <paramref name="columnUnit"/> must be the SAME unit the grid was built with — this class exists
    /// so a drawing's cell anchor resolves to the rectangle the cells actually occupy, and it hardcoded
    /// 7 while the builder measured the real face, so the two disagreed on every workbook whose body
    /// font was not Calibri-like. <paramref name="rows"/> is the builder's
    /// <see cref="SheetGridBuilder.RowHeights"/> for the same reason, and <paramref name="above"/> the
    /// rows it puts over the range (<see cref="SheetPrinting.RowsAbove"/>).
    /// </remarks>
    public SheetGeometry(S.Worksheet worksheet, SheetRange range, double scale, ColumnUnit columnUnit, SheetRows rows, IReadOnlyList<int>? above = null)
    {
        this.range = range;
        this.rows = rows;
        this.above = above ?? [];

        columnWidths = columnUnit.Widths(worksheet, range, scale);
    }

    public IReadOnlyList<double> ColumnWidths => columnWidths;

    public double RowHeight(int row) =>
        rows.Height(row);

    /// <summary>What a drawing's vertical EMU go through onto the page beside the sheet's scale (<see cref="SheetRows.PrintRatio"/>).</summary>
    public double PrintRatio => rows.PrintRatio;

    /// <summary>
    /// Distance in points from the grid's left edge to the left edge of a 1-based column. Columns
    /// before the range contribute nothing, and one past the end returns the full width, so a
    /// drawing anchored outside the range clamps to it rather than landing at a negative offset.
    /// </summary>
    public double ColumnLeft(int column)
    {
        var offset = 0d;
        for (var i = 0; i < columnWidths.Length && range.FirstColumn + i < column; i++)
        {
            offset += columnWidths[i];
        }

        return offset;
    }

    /// <summary>Distance in points from the grid's top edge to the top of a 1-based row.</summary>
    public double RowTop(int row)
    {
        var offset = 0d;
        foreach (var title in above)
        {
            if (title >= row)
            {
                return offset;
            }

            offset += RowHeight(title);
        }

        for (var r = range.FirstRow; r < row && r <= range.LastRow; r++)
        {
            offset += RowHeight(r);
        }

        return offset;
    }

    /// <summary>Whether any of the cells between two, 1-based and both included, is on the grid.</summary>
    public bool Holds(int firstRow, int firstColumn, int lastRow, int lastColumn) =>
        lastColumn >= range.FirstColumn &&
        firstColumn <= range.LastColumn &&
        (lastRow >= range.FirstRow &&
         firstRow <= range.LastRow ||
         above.Any(_ => _ >= firstRow && _ <= lastRow));

    public double TotalWidth => columnWidths.Sum();
}

/// <summary>
/// A sheet's row heights in points (<see cref="SheetGridBuilder.RowHeights"/>): the rows
/// <c>sheetData</c> holds, and <paramref name="Absent"/> for a row it leaves out.
/// <paramref name="PrintRatio"/> is what Excel maps the sheet's height through onto the printer
/// (<see cref="ExcelRowHeights.PrintRatio"/>), 1 for a sheet drawn rather than printed: a drawing's
/// offset into its row and its height go through it as the rows do.
/// </summary>
sealed record SheetRows(IReadOnlyDictionary<int, double> Rows, double Absent, double PrintRatio = 1)
{
    public double Height(int row) => Rows.GetValueOrDefault(row, Absent);
}
