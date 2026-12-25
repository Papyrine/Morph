using System.Runtime.InteropServices;

/// <summary>
/// The ranges that start at one place, read once down to the lowest row any of them has reached: a running
/// total's next range is one row longer than the last, and only that row is new. What a shorter one comes
/// to is found from the tally kept every few rows, by adding up the few that are left.
///
/// It holds only cells that have been worked out, which <see cref="FormulaWorkbook.Settle"/> sees to
/// before a range is asked for, and is thrown away with the rest of the <see cref="RangeMemory"/>.
/// </summary>
sealed class RangeRun
{
    /// <summary>A range of so few rows is as well read through.</summary>
    public const int Short = 64;

    readonly FormulaSheet sheet;
    readonly RangeStart start;
    readonly List<RangeTally> marks = [];

    // The numbers in the order they are read, and the row of each.
    readonly List<double> numbers = [];
    readonly List<int> rows = [];

    // The first so many of them in order of size, twice: a running range's and a whole one's are often
    // asked for by turns.
    readonly List<double>[] sorted = [[], []];
    int lastSorted;

    readonly Furthest<double> furthest;

    // The texts, once a lookup has asked for one that need not be there.
    TextRun? texts;

    readonly Dictionary<Summarise, (int Count, FormulaValue Value)> summaries = [];

    // How often each of the first so many numbers comes, and the one that comes most often.
    readonly Dictionary<double, int> counts = [];
    (int Count, int Most, double Number) commonest;

    RangeTally tally;
    int reached;

    public RangeRun(FormulaSheet sheet, RangeStart start)
    {
        this.sheet = sheet;
        this.start = start;
        reached = start.FirstRow - 1;
        furthest = new(numbers, (left, right) => left.CompareTo(right));
    }

    /// <summary>The texts of the first column.</summary>
    public TextRun Texts => texts ??= new(sheet, start.FirstRow, start.FirstColumn);

    /// <summary>What the range down to a row comes to.</summary>
    public RangeTally Tally(int lastRow)
    {
        lastRow = Math.Min(lastRow, sheet.MaxRow);
        if (lastRow < start.FirstRow)
        {
            return default;
        }

        while (reached < lastRow)
        {
            var mark = start.FirstRow + (marks.Count + 1) * Short - 1;
            var end = Math.Min(lastRow, mark);
            Read(reached + 1, end);
            reached = end;
            if (end == mark)
            {
                marks.Add(tally);
            }
        }

        if (lastRow == reached)
        {
            return tally;
        }

        var whole = (lastRow - start.FirstRow + 1) / Short;
        var result = whole == 0 ? default : marks[whole - 1];
        foreach (var cell in sheet.In(start.FirstRow + whole * Short, start.FirstColumn, lastRow, start.LastColumn))
        {
            if (!sheet.LeavesOut(cell, start.Filter))
            {
                result.Add(cell);
            }
        }

        return result;
    }

    void Read(int firstRow, int lastRow)
    {
        foreach (var cell in sheet.In(firstRow, start.FirstColumn, lastRow, start.LastColumn))
        {
            if (sheet.LeavesOut(cell, start.Filter))
            {
                continue;
            }

            tally.Add(cell);
            if (cell.Value.IsNumber)
            {
                numbers.Add(cell.Value.Number);
                rows.Add(cell.Row);
            }
        }
    }

    /// <summary>The first of the numbers, as many as a <see cref="Tally"/> has said there are.</summary>
    public ReadOnlySpan<double> Numbers(int count) =>
        CollectionsMarshal.AsSpan(numbers)[..count];

    /// <summary>
    /// The same numbers in order of size. The next range's are had from the last one's by putting in, or
    /// taking out, the few by which they differ.
    /// </summary>
    public ReadOnlySpan<double> Sorted(int count)
    {
        var nearest = Math.Abs(count - sorted[0].Count) <= Math.Abs(count - sorted[1].Count) ? 0 : 1;
        if (Math.Abs(count - sorted[nearest].Count) > Short)
        {
            nearest = 1 - lastSorted;
            sorted[nearest].Clear();
            sorted[nearest].AddRange(Numbers(count));
            sorted[nearest].Sort();
        }

        lastSorted = nearest;
        var list = sorted[nearest];
        while (list.Count < count)
        {
            var number = numbers[list.Count];
            list.Insert(SortedNumbers.Below(CollectionsMarshal.AsSpan(list), number), number);
        }

        while (list.Count > count)
        {
            list.RemoveAt(SortedNumbers.Below(CollectionsMarshal.AsSpan(list), numbers[list.Count - 1]));
        }

        return CollectionsMarshal.AsSpan(list);
    }

    /// <summary>
    /// What a function makes of the first so many numbers, in the order they are read or of their size.
    /// The last answer is kept, since a range that does not move is asked the same in every row.
    /// </summary>
    public FormulaValue Summary(Summarise summarise, int count, bool inOrder)
    {
        if (summaries.TryGetValue(summarise, out var known) &&
            known.Count == count)
        {
            return known.Value;
        }

        var value = summarise(inOrder ? Sorted(count) : Numbers(count));
        summaries[summarise] = (count, value);
        return value;
    }

    /// <summary>
    /// The one of the first so many numbers that comes most often, the first to come so often where several do; null
    /// where none comes twice. The next range's is had from the last one's and the numbers there are more.
    /// </summary>
    public double? Commonest(int count)
    {
        if (count < commonest.Count)
        {
            counts.Clear();
            commonest = default;
        }

        foreach (var number in Numbers(count)[commonest.Count..])
        {
            ref var times = ref CollectionsMarshal.GetValueRefOrAddDefault(counts, number, out _);
            times++;
            if (times > commonest.Most)
            {
                commonest = commonest with {Most = times, Number = number};
            }
        }

        commonest.Count = count;
        return commonest.Most > 1 ? commonest.Number : null;
    }

    /// <summary>
    /// The row of the last of the first so many numbers before the first that is more than one, or with
    /// <paramref name="descending"/> less than it, which is where an approximate lookup stops. 0 when the
    /// very first is.
    /// </summary>
    public int LastBefore(double wanted, int count, bool descending)
    {
        var before = furthest.Before(wanted, count, descending);
        return before == 0 ? 0 : rows[before - 1];
    }
}
