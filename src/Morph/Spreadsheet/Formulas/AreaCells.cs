/// <summary>
/// The cells a sheet has within an area, row by row and each row left to right, which is the order Excel
/// adds them up in. A <c>foreach</c> over it allocates nothing for an area of one column.
/// </summary>
struct AreaCells
{
    readonly int lastRow;

    // Of an area one column wide, its cells and where it has got to.
    readonly FormulaColumn? only;
    int position;

    // Of a wider one the same for each column that has cells, the row it is at and the column in it.
    readonly FormulaColumn[]? columns;
    readonly int[]? positions;
    int row;
    int at;

    public AreaCells(FormulaSheet sheet, int firstRow, int firstColumn, int lastRow, int lastColumn)
    {
        this.lastRow = lastRow;
        var first = FormulaSheet.From(sheet.Columns, firstColumn);
        var past = first;
        while (past < sheet.Columns.Count &&
               sheet.Columns[past].Number <= lastColumn)
        {
            past++;
        }

        if (past == first)
        {
            return;
        }

        if (past == first + 1)
        {
            only = sheet.Columns[first];
            position = only.From(firstRow) - 1;
            return;
        }

        columns = new FormulaColumn[past - first];
        positions = new int[past - first];
        at = columns.Length;
        for (var index = 0; index < columns.Length; index++)
        {
            columns[index] = sheet.Columns[first + index];
            positions[index] = columns[index].From(firstRow);
        }
    }

    public FormulaCell Current { get; private set; } = null!;

    public readonly AreaCells GetEnumerator() => this;

    public bool MoveNext()
    {
        if (only != null)
        {
            position++;
            if (position >= only.Count)
            {
                return false;
            }

            Current = only[position];
            return Current.Row <= lastRow;
        }

        if (columns == null)
        {
            return false;
        }

        while (true)
        {
            for (; at < columns.Length; at++)
            {
                var place = positions![at];
                if (place < columns[at].Count &&
                    columns[at][place].Row == row)
                {
                    Current = columns[at][place];
                    positions[at]++;
                    at++;
                    return true;
                }
            }

            row = NextRow();
            if (row > lastRow)
            {
                return false;
            }

            at = 0;
        }
    }

    readonly int NextRow()
    {
        var least = int.MaxValue;
        for (var index = 0; index < columns!.Length; index++)
        {
            if (positions![index] < columns[index].Count)
            {
                least = Math.Min(least, columns[index][positions[index]].Row);
            }
        }

        return least;
    }

    /// <summary>The cells as a list, for a caller that adds cells to the sheet while it goes through them.</summary>
    public readonly List<FormulaCell> ToList()
    {
        var list = new List<FormulaCell>();
        foreach (var cell in this)
        {
            list.Add(cell);
        }

        return list;
    }
}
