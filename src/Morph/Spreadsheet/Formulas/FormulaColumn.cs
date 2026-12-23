/// <summary>
/// One column's cells in the order of their rows, so a range of it is a run of this list and not a cell
/// looked up for each row; and, while the workbook is worked out, its formulas with which of them are
/// done (<see cref="FormulaWorkbook.Recalculate"/>).
/// </summary>
sealed class FormulaColumn(int number)
{
    readonly List<FormulaCell> cells = [];
    readonly List<FormulaCell> formulas = [];

    // For each formula the place of the next one still to do, itself while it is: a done one points on
    // past itself, and the way there is shortened as it is walked. So finding the next of a range is
    // near to one step however many of the range are done, where reading each made a running total's
    // recalculation quadratic.
    int[] next = [];

    public int Number { get; } = number;

    public IReadOnlyList<FormulaCell> Cells => cells;

    public int Count => cells.Count;

    public FormulaCell this[int index] => cells[index];

    public bool HasFormulas => formulas.Count > 0;

    /// <summary>Whether some cell in it rests on TODAY, RAND and the like.</summary>
    public bool Volatile { get; private set; }

    /// <summary>Where its values stand, once lookups have asked often enough (<see cref="RangeMemory.Index"/>).</summary>
    public ColumnIndex? Index { get; set; }

    /// <summary>Its numbers in a row, once SUMPRODUCT has asked often enough (<see cref="RangeMemory.Numbers"/>).</summary>
    public ColumnNumbers? Numbers { get; set; }

    /// <summary>How often it has been gone through with neither.</summary>
    public int Asked { get; set; }

    public void Forget()
    {
        Index = null;
        Numbers = null;
        Asked = 0;
    }

    /// <summary>The place of the first cell at or below a row; the count when there is none.</summary>
    public int From(int row) =>
        From(cells, row);

    public FormulaCell? Find(int row)
    {
        var index = From(cells, row);
        if (index < cells.Count &&
            cells[index].Row == row)
        {
            return cells[index];
        }

        return null;
    }

    public void Add(FormulaCell cell)
    {
        // A sheet is read down its rows, so nearly every cell goes last.
        if (cells.Count == 0 ||
            cells[^1].Row < cell.Row)
        {
            cells.Add(cell);
            return;
        }

        cells.Insert(From(cells, cell.Row), cell);
    }

    static int From(List<FormulaCell> list, int row)
    {
        // Most columns are filled without a gap, so the row says the place.
        if (list.Count == 0 ||
            row <= list[0].Row)
        {
            return 0;
        }

        var guess = row - list[0].Row;
        if (guess < list.Count &&
            list[guess].Row == row)
        {
            return guess;
        }

        var low = 0;
        var high = list.Count;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (list[middle].Row < row)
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

    /// <summary>Finds the formulas that are pending, which are all still to do.</summary>
    public void FindFormulas()
    {
        formulas.Clear();
        Volatile = false;
        foreach (var cell in cells)
        {
            if (cell is
                {
                    HasFormula: true,
                    State: CellState.Pending
                })
            {
                cell.Place = formulas.Count;
                formulas.Add(cell);
            }
        }

        next = new int[formulas.Count + 1];
        Restart();
    }

    /// <summary>Makes every formula one still to do.</summary>
    public void Restart()
    {
        for (var index = 0; index < next.Length; index++)
        {
            next[index] = index;
        }
    }

    public bool IsDone(FormulaCell cell) =>
        next[cell.Place] != cell.Place;

    public void Done(FormulaCell cell) =>
        next[cell.Place] = cell.Place + 1;

    /// <summary>Takes in a formula that has just been worked out.</summary>
    public void WorkedOut(FormulaCell cell)
    {
        Done(cell);
        Volatile |= cell.Volatile;
        Index?.Add(cell);
        Numbers?.Add(cell);
    }

    /// <summary>The first formula in some rows still to do.</summary>
    public FormulaCell? ToDo(int firstRow, int lastRow)
    {
        if (formulas.Count == 0)
        {
            return null;
        }

        var index = From(formulas, firstRow);
        while (next[index] != index)
        {
            next[index] = next[next[index]];
            index = next[index];
        }

        if (index < formulas.Count &&
            formulas[index].Row <= lastRow)
        {
            return formulas[index];
        }

        return null;
    }
}
