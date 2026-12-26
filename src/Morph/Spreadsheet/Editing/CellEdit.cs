/// <summary>
/// One cell to set, by its row and column from 1, to what was typed into it — a formula with its
/// <c>=</c>, a number, text — or to nothing, which clears what it holds and keeps how it looks.
/// </summary>
sealed record CellEdit(int Row, int Column, string? Input)
{
    /// <summary>
    /// The cell it was typed for, where it goes in others as well (Ctrl+Enter): a formula's references are moved by as far
    /// as this one is from that.
    /// </summary>
    public (int Row, int Column)? TypedFor { get; init; }

    /// <summary>
    /// Pasted rather than typed: what cannot be read as a formula is then text, as Excel has it, and is not refused.
    /// </summary>
    public bool IsPasted { get; init; }
}
