/// <summary>
/// The numbers of some columns, so that the largest, the middle one or how many there are under another is known for
/// the cells from any row until any other without putting them in order: <c>MEDIAN(C2:C$9)</c>,
/// <c>RANK(C2,C2:C$9)</c>, the median of the last quarter. Ranges that start in one row have their numbers in order
/// already (<see cref="RangeRun.Sorted"/>). It has them down the sheet as well, for what goes through all of a range,
/// <c>STDEV(C2:C$9)</c>, and need not go through its cells.
/// </summary>
sealed class SizedNumbers
{
    // The row of each number, down the sheet, the numbers so, and the numbers in order of size.
    readonly int[] rows;
    readonly double[] numbers;
    readonly double[] sorted;

    // The place of each in the order of size, and of the first that is the same as it.
    readonly int[] ranks;
    readonly int[] same;

    // How often each has been come to, all 0 but while they are counted.
    int[] counts = [];

    public SizedNumbers(List<int> rows, List<double> numbers)
    {
        this.rows = [.. rows];
        this.numbers = [.. numbers];
        sorted = [.. numbers];
        var bySize = Places(sorted.Length);
        Array.Sort(sorted, bySize);
        ranks = new int[bySize.Length];
        same = new int[bySize.Length];
        var first = 0;
        for (var rank = 0; rank < ranks.Length; rank++)
        {
            first = sorted[rank] == sorted[first] ? first : rank;
            ranks[bySize[rank]] = rank;
            same[bySize[rank]] = first;
        }
    }

    [field: AllowNull]
    OrderedPairs Pairs => field ??= new(Places(sorted.Length), ranks, null);

    static int[] Places(int count) =>
        [.. Enumerable.Range(0, count)];

    public int Count => rows.Length;

    /// <summary>Which of them are in the cells from a row until another, that one included.</summary>
    public (int From, int To) Within(int firstRow, int lastRow) =>
        (From(firstRow), From(lastRow + 1));

    // The first number at or after a row. A row has as many as there are columns.
    int From(int row)
    {
        var low = 0;
        var high = rows.Length;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (rows[middle] < row)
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

    /// <summary>Those, as they stand down the sheet.</summary>
    public ReadOnlySpan<double> Of((int From, int To) within) =>
        numbers.AsSpan(within.From, within.To - within.From);

    /// <summary>The one of those that comes most often, the first to come so often where several do; null where none comes twice.</summary>
    public double? Commonest((int From, int To) within)
    {
        if (counts.Length == 0)
        {
            counts = new int[same.Length];
        }

        var among = same.AsSpan(within.From, within.To - within.From);
        var most = 1;
        var commonest = -1;
        foreach (var number in among)
        {
            var count = ++counts[number];
            if (count > most)
            {
                most = count;
                commonest = number;
            }
        }

        foreach (var number in among)
        {
            counts[number] = 0;
        }

        return commonest < 0 ? null : sorted[commonest];
    }

    /// <summary>
    /// How many of those are the same as each where it first stands, and 0 for one that is there again, as FREQUENCY
    /// counts numbers up to themselves.
    /// </summary>
    public void Frequencies((int From, int To) within, Span<double> into)
    {
        if (counts.Length == 0)
        {
            counts = new int[same.Length];
        }

        var among = same.AsSpan(within.From, within.To - within.From);
        foreach (var number in among)
        {
            counts[number]++;
        }

        for (var index = 0; index < among.Length; index++)
        {
            into[index] = counts[among[index]];
            counts[among[index]] = 0;
        }
    }

    /// <summary>The number that has so many of those under it.</summary>
    public double At((int From, int To) within, int place) =>
        sorted[Pairs.At(within, place)];

    /// <summary>How many of those are less than a number, to the last bit.</summary>
    public int Below((int From, int To) within, double number) =>
        Pairs.Under(within, SortedNumbers.Below(sorted, number)).Count;

    /// <summary>How many of those are a number or less.</summary>
    public int UpTo((int From, int To) within, double number) =>
        Pairs.Under(within, SortedNumbers.UpTo(sorted, number)).Count;
}
