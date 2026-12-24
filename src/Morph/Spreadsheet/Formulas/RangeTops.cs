/// <summary>
/// Where the ranges formulas ask of some columns have started: the highest row, and how often each row has been
/// asked for.
/// </summary>
sealed class RangeTops
{
    readonly Dictionary<int, int> asked = [];

    public int Highest { get; private set; } = int.MaxValue;

    /// <summary>Takes in a range that starts in a row, and gives how many have started there.</summary>
    public int Add(int row)
    {
        Highest = Math.Min(Highest, row);
        asked.TryGetValue(row, out var count);
        asked[row] = count + 1;
        return count + 1;
    }
}
