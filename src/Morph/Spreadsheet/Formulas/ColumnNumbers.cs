/// <summary>
/// A column's numbers by their rows, one after the other as SUMPRODUCT goes through them, and 0 for a cell
/// with none. As with <see cref="ColumnIndex"/> it knows the cells that have been worked out, and is told
/// of the others as they are.
/// </summary>
sealed class ColumnNumbers
{
    double[] numbers;

    public ColumnNumbers(FormulaColumn column, int lastRow)
    {
        numbers = new double[lastRow + 1];
        foreach (var cell in column.Cells)
        {
            if (cell.State == CellState.Computed)
            {
                Add(cell);
            }
        }
    }

    public void Add(FormulaCell cell)
    {
        if (cell.Value.IsNumber)
        {
            numbers[cell.Row] = cell.Value.Number;
        }
    }

    /// <summary>The numbers of some rows, of which the last can be past the last with a cell.</summary>
    public ReadOnlyMemory<double> Rows(int firstRow, int lastRow)
    {
        if (lastRow >= numbers.Length)
        {
            Array.Resize(ref numbers, lastRow + 1);
        }

        return numbers.AsMemory(firstRow, lastRow - firstRow + 1);
    }
}
