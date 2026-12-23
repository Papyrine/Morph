using System.Runtime.InteropServices;

/// <summary>
/// What has been learnt of the ranges formulas read while a workbook is worked out, so that a formula
/// filled down thousands of rows does not read thousands of rows in each: without it a column of running
/// totals, or of lookups in one list, takes four times as long for twice the rows.
///
/// It is learnt of cells that have been worked out and will not change, so the answers are the ones reading
/// the range through would give, to the last bit. An array formula writes cells that are not its own, and
/// the next recalculation writes them all: either way everything is forgotten
/// (<see cref="FormulaWorkbook.Recalculate"/>).
/// </summary>
sealed class RangeMemory(FormulaWorkbook book)
{
    // A range asked for no more often than this is read through each time: a window that slides down a
    // column never starts twice at one place, and nothing would be had for what remembering it costs.
    const int seldom = 2;

    readonly Dictionary<RangeStart, (int Asked, RangeRun? Run)> runs = [];
    readonly Stack<List<double>> lists = [];

    public void Forget() =>
        runs.Clear();

    /// <summary>
    /// What there is to know of the ranges that start where an area does, or null while it is better read
    /// through. Its cells have to have been worked out (<see cref="FormulaWorkbook.Settle"/>).
    /// </summary>
    public RangeRun? Run(FormulaArea area, RangeFilter filter = RangeFilter.None)
    {
        if (!book.Remembers ||
            area.Sheet < 0 ||
            area.Sheet >= book.Sheets.Count)
        {
            return null;
        }

        var sheet = book.Sheets[area.Sheet];
        if (Math.Min(area.LastRow, sheet.MaxRow) - area.FirstRow < RangeRun.Short)
        {
            return null;
        }

        var start = new RangeStart(area.Sheet, area.FirstRow, area.FirstColumn, Math.Min(area.LastColumn, sheet.MaxColumn), filter);
        ref var known = ref CollectionsMarshal.GetValueRefOrAddDefault(runs, start, out _);
        if (known.Asked < seldom)
        {
            known.Asked++;
            return null;
        }

        return known.Run ??= new(sheet, start);
    }

    /// <summary>A list for a formula to put a range's numbers in, to be handed back once it is done.</summary>
    public List<double> Rent()
    {
        if (lists.TryPop(out var list))
        {
            return list;
        }

        return [];
    }

    public void Return(List<double> list)
    {
        list.Clear();
        lists.Push(list);
    }
}
