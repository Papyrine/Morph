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
    readonly Dictionary<ConditionalKey, ConditionalRun> conditionals = [];
    readonly List<FormulaColumn> columns = [];
    readonly Stack<List<double>> lists = [];

    public void Forget()
    {
        runs.Clear();
        conditionals.Clear();
        foreach (var column in columns)
        {
            column.Forget();
        }

        columns.Clear();
    }

    /// <summary>
    /// What there is to know of the ranges that start where an area does, or null while it is better read
    /// through. Its cells have to have been worked out (<see cref="FormulaWorkbook.Settle"/>).
    /// </summary>
    public RangeRun? Run(FormulaArea area, RangeFilter filter = RangeFilter.None)
    {
        if (IsShort(area))
        {
            return null;
        }

        var sheet = book.Sheets[area.Sheet];
        var start = new RangeStart(area.Sheet, area.FirstRow, area.FirstColumn, Math.Min(area.LastColumn, sheet.MaxColumn), filter);
        ref var known = ref CollectionsMarshal.GetValueRefOrAddDefault(runs, start, out _);
        if (known.Asked < seldom)
        {
            known.Asked++;
            return null;
        }

        return known.Run ??= new(sheet, start);
    }

    /// <summary>
    /// Where the values stand in the column an area is of, or null while it is better gone through. As
    /// with <see cref="Run"/>, the area's cells have to have been worked out.
    /// </summary>
    public ColumnIndex? Index(FormulaArea area)
    {
        if (AskedOften(area) is not { } column)
        {
            return null;
        }

        return column.Index ??= new(column, book.DateSystem);
    }

    /// <summary>The numbers of an area one column wide, 0 for a cell with none, on the same terms.</summary>
    public ReadOnlyMemory<double>? Numbers(FormulaArea area)
    {
        if (AskedOften(area) is not { } column)
        {
            return null;
        }

        column.Numbers ??= new(column, book.Sheets[area.Sheet].MaxRow);
        return column.Numbers.Rows(area.FirstRow, area.LastRow);
    }

    FormulaColumn? AskedOften(FormulaArea area)
    {
        if (area.FirstColumn != area.LastColumn ||
            IsShort(area) ||
            book.Sheets[area.Sheet].Column(area.FirstColumn) is not { } column)
        {
            return null;
        }

        if (column.Asked >= seldom)
        {
            return column;
        }

        if (column.Asked == 0)
        {
            columns.Add(column);
        }

        column.Asked++;
        return null;
    }

    /// <summary>What a set of criteria has come to so far, for the next formula that asks the same; null when nothing is remembered.</summary>
    public ConditionalRun? Conditional(ConditionalKey key)
    {
        if (!book.Remembers)
        {
            return null;
        }

        ref var run = ref CollectionsMarshal.GetValueRefOrAddDefault(conditionals, key, out _);
        return run ??= new();
    }

    bool IsShort(FormulaArea area) =>
        !book.Remembers ||
        area.Sheet < 0 ||
        area.Sheet >= book.Sheets.Count ||
        Math.Min(area.LastRow, book.Sheets[area.Sheet].MaxRow) - area.FirstRow < RangeRun.Short;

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
