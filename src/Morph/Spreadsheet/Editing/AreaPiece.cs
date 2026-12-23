/// <summary>
/// A piece of an area that an edit moves.
/// </summary>
/// <param name="From">The cells as they were.</param>
/// <param name="Row">The row the first of them is in now.</param>
/// <param name="Column">The column the first of them is in now.</param>
/// <param name="To">The cells they are now: as many as they were, or more along an axis where they are one,
/// when new cells look as that one does.</param>
/// <param name="Sheet">The sheet they moved to; null where they stayed on their own.</param>
readonly record struct AreaPiece(SheetRange From, int Row, int Column, SheetRange To, string? Sheet = null);
