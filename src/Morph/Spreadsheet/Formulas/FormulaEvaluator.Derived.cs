// What functions and operators make of ranges cell by cell, worked out once for all the formulas that have it in them.
sealed partial class FormulaEvaluator
{
    /// <summary>
    /// The cells that hold, row by row, what a function or an operator makes of some columns, <c>MONTH(A2:A9)</c> or
    /// <c>A2:A9&amp;B2:B9</c>. Where formulas have asked for it often enough it is worked out for every row there is
    /// and kept beside the workbook (<see cref="RangeMemory.Derived"/>), so that <c>(MONTH(A2:A9)=D2)*C2:C9</c>
    /// filled down goes through no more rows than <c>(B2:B9=D2)*C2:C9</c> does. Null until then, and where it goes by
    /// more than the cells of its own row or not all it reads has been worked out.
    /// </summary>
    public FormulaArea? Derived(FormulaNode node)
    {
        if (Work != ArrayWork.All ||
            !Book.Remembers ||
            !CellByCell.Is(this, node) ||
            !IsSettled(node))
        {
            return null;
        }

        var cells = new CellByCell(this);
        if (!cells.TryRead(node) ||
            cells.Rows is not var (first, last) ||
            last - first < RangeRun.Short)
        {
            return null;
        }

        var bottom = Math.Max(Book.MaxRow, last);
        foreach (var area in cells.Read)
        {
            if (!Book.IsSettled(area with {FirstRow = 1, LastRow = Math.Max(area.LastRow, bottom)}))
            {
                return null;
            }

            // What rests on TODAY or RAND in it makes the result rest on it too.
            Tally(area, RangePart.Counts);
        }

        var found = Book.Memory.Derived(
            cells.Down(bottom),
            last - first + 1,
            bottom,
            () =>
            {
                var isVolatile = Volatile;
                var values = cells.Values(node, bottom);
                WentThrough(bottom);

                // The rows further up or down than the formula reads do not make it so.
                Volatile = isVolatile;
                return values;
            });
        return found is var (sheet, column) ? new(sheet, first, column, last, column) : null;
    }

    /// <summary>
    /// The array that operators and functions make of ranges and values in an array formula, where others have asked
    /// for the same one; null where they have not, or it goes by more than those.
    /// </summary>
    public RememberedArray? Remembered(FormulaNode node)
    {
        var cells = new CellByCell(this);
        if (!ArrayMode ||
            !Book.Remembers ||
            !CellByCell.Is(this, node) ||
            !IsSettled(node) ||
            !cells.TryRead(node) ||
            !cells.Parts.Exists(_ => _.Area.Rows >= RangeRun.Short))
        {
            return null;
        }

        foreach (var area in cells.Read)
        {
            // What rests on TODAY or RAND in it makes the result rest on it too.
            Tally(area, RangePart.Counts);
        }

        return Book.Memory.Array(
            new([.. cells.Parts]),
            () => Evaluate(node) is {IsArray: true} array ? new RememberedArray(array, cells.Parts) : null);
    }
}
