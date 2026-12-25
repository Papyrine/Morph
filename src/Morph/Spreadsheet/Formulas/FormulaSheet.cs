/// <summary>One sheet's cells, found by position and walked in order.</summary>
sealed class FormulaSheet(string name, int index)
{
    // In the order they were added, which for a file is the order it holds them in.
    readonly List<FormulaCell> cells = [];

    // The columns with a cell in them, left to right, and the same by number.
    readonly List<FormulaColumn> columns = [];
    FormulaColumn?[] byNumber = [];

    public string Name { get; } = name;

    public int Index { get; } = index;

    public HashSet<int> HiddenRows { get; } = [];

    /// <summary>The cells merged into one.</summary>
    public List<SheetRange> Merges { get; } = [];

    /// <summary>The last row and column holding a cell, which a whole-column reference is read to.</summary>
    public int MaxRow { get; private set; }

    public int MaxColumn { get; private set; }

    public IReadOnlyList<FormulaCell> Cells => cells;

    public IReadOnlyList<FormulaColumn> Columns => columns;

    public FormulaColumn? Column(int column)
    {
        if (column >= 0 &&
            column < byNumber.Length)
        {
            return byNumber[column];
        }

        return null;
    }

    /// <summary>The columns with a formula to be worked out in them, once <see cref="FindFormulas"/> has looked.</summary>
    public IReadOnlyList<FormulaColumn> FormulaColumns { get; private set; } = [];

    public void FindFormulas()
    {
        foreach (var column in columns)
        {
            column.FindFormulas();
        }

        FormulaColumns = [.. columns.Where(_ => _.HasFormulas)];
    }

    /// <summary>The place among some columns of the first at or right of one; the count when there is none.</summary>
    public static int From(IReadOnlyList<FormulaColumn> columns, int column)
    {
        var low = 0;
        var high = columns.Count;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (columns[middle].Number < column)
            {
                low = middle + 1;
            }
            else
            {
                high = middle;
            }
        }

        return low;
    }

    public FormulaCell? Find(int row, int column) =>
        Column(column)?.Find(row);

    // A column to put a cell in, made where the sheet has none.
    FormulaColumn Held(int column)
    {
        if (Column(column) is { } existing)
        {
            return existing;
        }

        var held = new FormulaColumn(column);
        if (column >= byNumber.Length)
        {
            Array.Resize(ref byNumber, Math.Max(column + 1, byNumber.Length * 2));
        }

        byNumber[column] = held;
        columns.Insert(From(columns, column), held);
        return held;
    }

    public FormulaCell Add(int row, int column)
    {
        var held = Held(column);
        if (held.Find(row) is { } existing)
        {
            return existing;
        }

        var cell = new FormulaCell(row, column, Index);
        Stand(cell, held);
        return cell;
    }

    void Stand(FormulaCell cell, FormulaColumn column)
    {
        cells.Add(cell);
        column.Add(cell);
        MaxRow = Math.Max(MaxRow, cell.Row);
        MaxColumn = Math.Max(MaxColumn, cell.Column);
    }

    /// <summary>Takes out the cells that hold nothing but what a formula has filled them with.</summary>
    public void ForgetSpilled()
    {
        if (!cells.Exists(_ => _.SpilledFrom != null))
        {
            return;
        }

        var kept = cells.Where(_ => _.SpilledFrom == null).ToList();
        cells.Clear();
        columns.Clear();
        byNumber = [];
        MaxRow = 0;
        MaxColumn = 0;
        foreach (var cell in kept)
        {
            Stand(cell, Held(cell.Column));
        }
    }

    public bool LeavesOut(FormulaCell cell, RangeFilter filter) =>
        filter != RangeFilter.None &&
        (cell.Subtotal || (filter == RangeFilter.SubtotalsAndHidden && HiddenRows.Contains(cell.Row)));

    /// <summary>
    /// How many rows of ranges formulas have gone through in it, with what is as much work beside. Only the
    /// tests ask: whether four times the rows take four times as much is counted, where a clock would say
    /// something else on another day.
    /// </summary>
    public long RowsRead { get; set; }

    /// <summary>The cells there are within an area, row by row.</summary>
    public AreaCells In(int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        RowsRead += Math.Max(0, Math.Min(lastRow, MaxRow) - firstRow + 1);
        return new(this, firstRow, firstColumn, lastRow, lastColumn);
    }
}
