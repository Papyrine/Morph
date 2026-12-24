/// <summary>
/// An entry of a chart's legend as <see cref="LegendLayout"/> sets it: which it is, its name and how much
/// room that takes, the left of its key, and the middle of the key, which is that of the name's first line.
/// </summary>
readonly record struct LegendEntry(int Index, string Text, float Width, int Lines, float X = 0, float Middle = 0)
{
    /// <summary>The width a name of several lines is wrapped in; null for one of a single line.</summary>
    public float? Room { get; init; }
}
