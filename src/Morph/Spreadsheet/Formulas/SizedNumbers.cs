/// <summary>
/// The numbers of some columns, so that the largest, the middle one or how many there are under another is known for
/// the cells from any row until any other without putting them in order: <c>MEDIAN(C2:C$9)</c>,
/// <c>RANK(C2,C2:C$9)</c>, the median of the last quarter. Ranges that start in one row have their numbers in order
/// already (<see cref="RangeRun.Sorted"/>).
/// </summary>
sealed class SizedNumbers
{
    // The row of each number, down the sheet, and the numbers in order of size.
    readonly int[] rows;
    readonly double[] sorted;
    readonly OrderedPairs pairs;

    public SizedNumbers(List<int> rows, List<double> numbers)
    {
        this.rows = [.. rows];
        sorted = [.. numbers];
        var bySize = Places(sorted.Length);
        Array.Sort(sorted, bySize);
        var ranks = new int[bySize.Length];
        for (var rank = 0; rank < ranks.Length; rank++)
        {
            ranks[bySize[rank]] = rank;
        }

        pairs = new(Places(sorted.Length), ranks, null);
    }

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

    /// <summary>The number that has so many of those under it.</summary>
    public double At((int From, int To) within, int place) =>
        sorted[pairs.At(within, place)];

    /// <summary>How many of those are less than a number, to the last bit.</summary>
    public int Below((int From, int To) within, double number) =>
        pairs.Under(within, SortedNumbers.Below(sorted, number)).Count;

    /// <summary>How many of those are a number or less.</summary>
    public int UpTo((int From, int To) within, double number) =>
        pairs.Under(within, SortedNumbers.UpTo(sorted, number)).Count;
}
