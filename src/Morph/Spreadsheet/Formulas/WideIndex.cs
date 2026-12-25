/// <summary>
/// Where the values stand in a range some columns wide, <c>SUMIF(B2:D9,B2,F2:H9)</c>, from what is known of each of
/// its columns (<see cref="ColumnIndex"/>). A place is a cell's number in it, counted along the rows from 0.
/// </summary>
sealed class WideIndex(FormulaArea area, IReadOnlyList<(int Column, ColumnIndex Index)> columns)
{
    /// <summary>How many texts have been held against a pattern so far.</summary>
    public long Work =>
        columns.Sum(_ => _.Index.Work);

    /// <summary>How many places a criterion holds in, or null where that is not known without looking at them all.</summary>
    public int? Count(FormulaCriterion criterion)
    {
        var count = 0;
        foreach (var (_, index) in columns)
        {
            if (!MatchingRows.TryFind(index, criterion, area.FirstRow, area.LastRow, out var rows))
            {
                return null;
            }

            count += rows.Count;
        }

        return count;
    }

    /// <summary>Those places, along the rows from the top, or null on the same terms.</summary>
    public int[]? Places(FormulaCriterion criterion)
    {
        var places = new List<int>();
        foreach (var (column, index) in columns)
        {
            if (!MatchingRows.TryFind(index, criterion, area.FirstRow, area.LastRow, out var rows))
            {
                return null;
            }

            foreach (var row in rows)
            {
                places.Add(Place(row, column));
            }
        }

        places.Sort();
        return [.. places];
    }

    /// <summary>How many places a number or a text stands in as <c>=</c> has it.</summary>
    public int Count(FormulaValue value) =>
        columns.Sum(_ => Rows(_.Index, value).Length);

    ReadOnlySpan<int> Rows(ColumnIndex index, FormulaValue value) =>
        value.IsNumber
            ? index.Rounded(value.Number, area.FirstRow, area.LastRow)
            : index.Words(value.Text, area.FirstRow, area.LastRow);

    /// <summary>Those places, along the rows from the top.</summary>
    public int[] Places(FormulaValue value)
    {
        var places = new List<int>();
        foreach (var (column, index) in columns)
        {
            foreach (var row in Rows(index, value))
            {
                places.Add(Place(row, column));
            }
        }

        places.Sort();
        return [.. places];
    }

    int Place(int row, int column) =>
        (row - area.FirstRow) * area.Columns + column;
}
