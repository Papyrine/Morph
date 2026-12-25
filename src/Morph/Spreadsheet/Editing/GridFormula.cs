/// <summary>
/// A formula of the grid's, made into what the formula bar shows when that is asked for: the grid is read again after
/// each edit, and few of its formulas are looked at.
/// </summary>
/// <param name="stored">The formula as the file has it.</param>
/// <param name="names">What it can name; null for an array formula, which is shown as it is.</param>
/// <param name="sheet">The place of its sheet.</param>
sealed class GridFormula(string stored, FormulaNames? names, int sheet)
{
    string? text;

    public string Text => text ??= Shown();

    string Shown()
    {
        if (names == null)
        {
            return FormulaText.ForDisplay(stored);
        }

        return FormulaText.ForDisplay(stored, names, sheet);
    }
}
