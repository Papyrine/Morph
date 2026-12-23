/// <summary>
/// An edit that moves cells, as whatever names them sees it: what a formula's references become, and
/// where an area of a sheet goes.
/// </summary>
abstract class CellMovement
{
    /// <summary>
    /// A formula with its references to the cells moved following them. Only those are rewritten; a formula
    /// that cannot be read is left as it is.
    /// </summary>
    /// <param name="formula">The formula, without its <c>=</c>.</param>
    /// <param name="ownSheet">The sheet the formula is on, which its references without a sheet's name
    /// name; null for a defined name's, which name their sheets.</param>
    /// <param name="ownTable">The table a structured reference without a table's name, <c>[@Price]</c>,
    /// stands in.</param>
    public abstract string Formula(string formula, string? ownSheet, string? ownTable = null);

    /// <summary>Whether the sheet's cells are among those moved, so a reference to it can change.</summary>
    public abstract bool Concerns(string sheet);

    /// <summary>
    /// The rows (or columns) at which what becomes of a cell, or of an end of a range, changes: the first of
    /// each stretch that goes the same way.
    /// </summary>
    public abstract IEnumerable<int> Edges(bool rows);

    /// <summary>
    /// Where an area of a sheet goes, in pieces that each go one way, with what of it was deleted left out.
    /// </summary>
    public abstract IEnumerable<AreaPiece> Pieces(string sheet, SheetRange area);
}
