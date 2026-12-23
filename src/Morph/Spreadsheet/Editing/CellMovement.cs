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
    /// <param name="landed">The sheet the formula itself moves to; null when it stays on its own.</param>
    public abstract string Formula(string formula, string? ownSheet, string? ownTable = null, string? landed = null);

    /// <summary>A rule's formula as it reads in the first of some of the rule's cells, moved with them.</summary>
    /// <param name="formula">The formula, without its <c>=</c>.</param>
    /// <param name="sheet">The sheet the cells are on.</param>
    /// <param name="cells">The cells, and where they go.</param>
    public virtual string RuleFormula(string formula, string sheet, AreaPiece cells) =>
        Formula(formula, sheet, null, cells.Sheet);

    /// <summary>Whether the sheet's cells are among those moved, so a reference to it can change.</summary>
    public abstract bool Concerns(string sheet);

    /// <summary>The sheet a cell moves to; null when it stays on its own.</summary>
    public virtual string? Landed(string sheet, int row, int column) => null;

    /// <summary>
    /// The rows (or columns) at which what becomes of a cell, or of an end of a range, changes: the first of
    /// each stretch that goes the same way.
    /// </summary>
    public abstract IEnumerable<int> Edges(bool rows);

    /// <summary>
    /// Where an area of a sheet goes, in pieces that each go one way, with what of it was deleted left out.
    /// </summary>
    /// <param name="sheet">The sheet the area is on.</param>
    /// <param name="area">The area.</param>
    /// <param name="alone">Whether a cell has one of what covers the area at most, a validation, so that a
    /// cell moved over another takes the other's away.</param>
    public abstract IEnumerable<AreaPiece> Pieces(string sheet, SheetRange area, bool alone);
}
