/// <summary>
/// The blocks read out of a page or a cell so far, and the inline content since the last of them, which is a
/// paragraph once the next block or the end is reached.
/// </summary>
sealed class HtmlBlocks
{
    public List<HtmlBlock> Read { get; } = [];

    public List<Run> Line { get; private set; } = [];

    /// <summary>Hands over the inline content gathered, leaving none.</summary>
    public List<Run> TakeLine()
    {
        var line = Line;
        Line = [];
        return line;
    }
}
