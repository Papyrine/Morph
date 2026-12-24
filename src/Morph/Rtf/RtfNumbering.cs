namespace Morph;

/// <summary>
/// An entry of the list override table, which is what a paragraph's <c>\ls</c> names: a list, where some of its
/// levels start anew, and the levels it has its own of.
/// </summary>
sealed record RtfNumbering(int List)
{
    public Dictionary<int, (int? Start, RtfLevel? Level)> Levels { get; } = [];
}
