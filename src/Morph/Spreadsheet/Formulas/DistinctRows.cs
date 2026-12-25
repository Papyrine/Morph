/// <summary>
/// Which rows of some columns are the same, as UNIQUE tells them apart, so that the different ones of a range that runs
/// down to the formula's own row, <c>UNIQUE(A$2:A9)</c>, are found without a value being looked at again.
/// </summary>
sealed class DistinctRows
{
    // For each row the first that is the same, both counted from 0.
    readonly int[] same;

    // How often each has been come to, all 0 but while they are counted.
    readonly int[] times;

    public DistinctRows(FormulaValue[,] values)
    {
        var lines = new ArrayLines(values, false);
        var known = new Dictionary<int, int>(lines);
        same = new int[lines.Count];
        times = new int[lines.Count];
        for (var line = 0; line < same.Length; line++)
        {
            same[line] = known.TryAdd(line, line) ? line : known[line];
        }
    }

    public int Count => same.Length;

    /// <summary>
    /// The first of each of those that are the same from one row until another, counted from 1, or those alone that
    /// are the same as no other.
    /// </summary>
    public List<int> Among(int firstRow, int lastRow, bool once)
    {
        var rows = new List<int>();
        for (var row = firstRow; row <= lastRow; row++)
        {
            if (times[same[row - 1]]++ == 0)
            {
                rows.Add(row);
            }
        }

        if (once)
        {
            rows.RemoveAll(_ => times[same[_ - 1]] > 1);
        }

        for (var row = firstRow; row <= lastRow; row++)
        {
            times[same[row - 1]] = 0;
        }

        return rows;
    }
}
