using System.Runtime.InteropServices;

/// <summary>
/// The rows of a column each value stands in, from the top down. Most values of a list looked up in stand
/// in one row, which is kept without a list of its own.
/// </summary>
sealed class RowsByKey<TKey>(IEqualityComparer<TKey>? comparer = null)
    where TKey : notnull
{
    // A row, or where there are more the complement of the place of their list.
    readonly Dictionary<TKey, int> places = new(comparer);
    readonly List<List<int>> lists = [];

    public void Add(TKey key, int row)
    {
        ref var place = ref CollectionsMarshal.GetValueRefOrAddDefault(places, key, out var known);
        if (!known)
        {
            place = row;
            return;
        }

        // What a row holds more than one of, as the characters of a text, comes one after the other.
        if (place == row)
        {
            return;
        }

        if (place > 0)
        {
            lists.Add([place]);
            place = ~(lists.Count - 1);
        }

        // A column is mostly worked out from the top down, but need not be.
        var rows = lists[~place];
        if (rows[^1] < row)
        {
            rows.Add(row);
            return;
        }

        var before = rows.BinarySearch(row);
        if (before < 0)
        {
            rows.Insert(~before, row);
        }
    }

    /// <summary>The rows a value stands in between two, those included.</summary>
    public ReadOnlySpan<int> Rows(TKey key, int firstRow, int lastRow)
    {
        ref var place = ref CollectionsMarshal.GetValueRefOrNullRef(places, key);
        if (Unsafe.IsNullRef(ref place))
        {
            return [];
        }

        if (place > 0)
        {
            if (place < firstRow ||
                place > lastRow)
            {
                return [];
            }

            return new(ref place);
        }

        var rows = CollectionsMarshal.AsSpan(lists[~place]);
        var from = From(rows, firstRow);
        return rows[from..Math.Max(from, From(rows, lastRow + 1))];
    }

    // The place of the first row at or after one.
    static int From(ReadOnlySpan<int> rows, int row)
    {
        var found = rows.BinarySearch(row);
        if (found < 0)
        {
            return ~found;
        }

        return found;
    }
}
