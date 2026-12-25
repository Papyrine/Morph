/// <summary>
/// The rows of a column where a criterion holds, from the top down: for a number the ones it stands in
/// and the ones text that reads as it does, which are never the same.
/// </summary>
ref struct MatchingRows(ReadOnlySpan<int> first, ReadOnlySpan<int> second)
{
    ReadOnlySpan<int> first = first;
    ReadOnlySpan<int> second = second;

    public readonly int Count => first.Length + second.Length;

    public int Current { get; private set; }

    /// <summary>All of them.</summary>
    public readonly ReadOnlySpan<int> ToSpan()
    {
        if (second.IsEmpty)
        {
            return first;
        }

        var rows = new int[Count];
        var count = 0;
        foreach (var row in this)
        {
            rows[count++] = row;
        }

        return rows;
    }

    public readonly MatchingRows GetEnumerator() => this;

    public readonly bool IsEmpty => first.IsEmpty && second.IsEmpty;

    public bool MoveNext()
    {
        if (IsEmpty)
        {
            return false;
        }

        Current = TakeFirst();
        return true;
    }

    /// <summary>The uppermost row, which is then no longer among them. There has to be one.</summary>
    public int TakeFirst() =>
        second.IsEmpty || (!first.IsEmpty && first[0] < second[0])
            ? Take(ref first, false)
            : Take(ref second, false);

    /// <summary>The same with the lowest.</summary>
    public int TakeLast() =>
        second.IsEmpty || (!first.IsEmpty && first[^1] > second[^1])
            ? Take(ref first, true)
            : Take(ref second, true);

    static int Take(ref ReadOnlySpan<int> rows, bool last)
    {
        var row = last ? rows[^1] : rows[0];
        rows = last ? rows[..^1] : rows[1..];
        return row;
    }

    /// <summary>
    /// The rows of a column a criterion holds in, where an index can tell: it asks for one number or text, or for
    /// texts like one with wildcards.
    /// </summary>
    public static bool TryFind(ColumnIndex index, FormulaCriterion criterion, int firstRow, int lastRow, out MatchingRows rows)
    {
        rows = default;
        if (criterion.Test != CriterionTest.Equal)
        {
            return false;
        }

        switch (criterion.Kind)
        {
            case CriterionKind.Number:
                rows = new(index.Rounded(criterion.Number, firstRow, lastRow), index.Readings(criterion.Number, firstRow, lastRow));
                return true;
            case CriterionKind.Text:
                rows = new(index.Words(criterion.Text, firstRow, lastRow), []);
                return true;
            case CriterionKind.Pattern when index.Alike(criterion.Text, criterion.Pattern!, firstRow, lastRow) is { } alike:
                rows = new(alike, []);
                return true;
            default:
                return false;
        }
    }
}
