/// <summary>
/// What Excel makes of formulas whose result is easy to get nearly right. Each expected value is what
/// Excel 16 gave when it was asked over COM, to the last bit of a number, so a value here is not one to
/// adjust when the engine's changes. A file for each rule.
/// </summary>
public partial class FormulaResultTests
{
    /// <summary>
    /// A formula worked out in a cell far from the ones given, as text: a number to its last digit, text in
    /// quotes, TRUE or FALSE, or an error's name. A cell given as text that starts with = is a formula.
    /// </summary>
    static string Result(string formula, IReadOnlyList<(string Cell, object Value)> cells, DateSystem dateSystem = DateSystem.From1900)
    {
        var book = new FormulaWorkbook(new(2026, 11, 10, 15, 30, 0))
        {
            DateSystem = dateSystem
        };
        var sheet = book.AddSheet("Sheet1");
        foreach (var (reference, value) in cells)
        {
            var range = CellReference.ParseRange(reference)!.Value;
            var cell = sheet.Add(range.FirstRow, range.FirstColumn);
            switch (value)
            {
                case string text when text.StartsWith('='):
                    cell.Formula = text[1..];
                    break;
                case string text:
                    cell.Value = FormulaValue.FromText(text);
                    break;
                case bool logical:
                    cell.Value = FormulaValue.FromBoolean(logical);
                    break;
                case FormulaError error:
                    cell.Value = FormulaValue.FromError(error);
                    break;
                default:
                    cell.Value = FormulaValue.FromNumber(Convert.ToDouble(value, CultureInfo.InvariantCulture));
                    break;
            }
        }

        var asked = sheet.Add(200, 40);
        asked.Formula = formula;
        book.Recalculate();
        if (asked.Unsupported)
        {
            return "unsupported";
        }

        if (asked.Value.IsNumber)
        {
            return asked.Value.Number.ToString("R", CultureInfo.InvariantCulture);
        }

        return asked.Value.ToString();
    }
}
