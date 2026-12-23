/// <summary>
/// A formula being put in its place in the calculation, and how far going through what it reads has got:
/// the area, and the place of the column in it.
/// </summary>
sealed class FormulaReading(FormulaCell cell, IEnumerator<FormulaArea> areas)
{
    public FormulaCell Cell { get; } = cell;

    public IEnumerator<FormulaArea> Areas { get; } = areas;

    public FormulaArea? Area { get; set; }

    public int Column { get; set; }
}
