/// <summary>
/// The rows of a column where a criterion holds, from the top down: for a number the ones it stands in
/// and the ones text that reads as it does.
/// </summary>
ref struct MatchingRows(ReadOnlySpan<int> first, ReadOnlySpan<int> second)
{
    ReadOnlySpan<int> first = first;
    ReadOnlySpan<int> second = second;

    public readonly int Count => first.Length + second.Length;

    public int Current { get; private set; }

    public readonly MatchingRows GetEnumerator() => this;

    public bool MoveNext()
    {
        if (!second.IsEmpty &&
            (first.IsEmpty || second[0] < first[0]))
        {
            Current = second[0];
            second = second[1..];
            return true;
        }

        if (first.IsEmpty)
        {
            return false;
        }

        Current = first[0];
        first = first[1..];
        return true;
    }

    /// <summary>The rows of a column a criterion holds in, where an index can tell: it asks for one number or text.</summary>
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
            default:
                return false;
        }
    }
}
