/// <summary>
/// For each of some values down a column the largest, and the least, there is up to it, which only ever go one
/// way. So where an approximate lookup stops, at the first value past the one it looks for, is found by halving
/// although the values are in no order.
/// </summary>
sealed class Furthest<TValue>(IReadOnlyList<TValue> values, Comparison<TValue> compare)
{
    readonly List<TValue> largest = [];
    readonly List<TValue> least = [];

    /// <summary>
    /// How many of the first so many values come before the first that is more than one, or with
    /// <paramref name="descending"/> less than it.
    /// </summary>
    public int Before(TValue wanted, int count, bool descending)
    {
        var known = descending ? least : largest;
        var past = descending ? -1 : 1;
        for (var index = known.Count; index < count; index++)
        {
            var value = values[index];
            known.Add(index > 0 && Math.Sign(compare(known[index - 1], value)) == past ? known[index - 1] : value);
        }

        var low = 0;
        var high = count;
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (Math.Sign(compare(known[middle], wanted)) == past)
            {
                high = middle;
            }
            else
            {
                low = middle + 1;
            }
        }

        return low;
    }
}
