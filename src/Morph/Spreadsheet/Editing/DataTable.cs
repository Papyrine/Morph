using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// A what-if data table, which the formula in the first of the cells it fills describes: the cells, and the
/// one or two its values are tried in (<c>r1</c>, <c>r2</c>), always on its own sheet. What an edit does to it
/// is Excel's (Excel 16 over COM, 2026-12-24): those are moved with their cells, and an input that is gone, or
/// on another sheet than the table, is marked so (<c>del1</c>, <c>del2</c>) and left as it was written.
/// </summary>
sealed class DataTable
{
    /// <summary>What Excel says of an edit that would leave some of a table's cells and not others.</summary>
    public const string Part = "Can't change part of a data table.";

    readonly S.CellFormula formula;

    DataTable(S.CellFormula formula, SheetRange filled)
    {
        this.formula = formula;
        Filled = filled;
    }

    /// <summary>The cells it fills.</summary>
    public SheetRange Filled { get; }

    // Those with the values it tries, and the formulas it tries them in: above, and to the left.
    SheetRange Block =>
        Filled with
        {
            FirstRow = Math.Max(1, Filled.FirstRow - 1),
            FirstColumn = Math.Max(1, Filled.FirstColumn - 1)
        };

    public static List<DataTable> On(S.Worksheet worksheet)
    {
        var tables = new List<DataTable>();
        foreach (var formula in worksheet.Descendants<S.CellFormula>())
        {
            if (formula.FormulaType?.Value == S.CellFormulaValues.DataTable &&
                CellReference.ParseRange(formula.Reference?.Value) is { } filled)
            {
                tables.Add(new(formula, filled));
            }
        }

        return tables;
    }

    /// <summary>
    /// Whether rows or columns would be inserted inside the table, or deleted from it without every one it
    /// fills going.
    /// </summary>
    public bool IsDividedBy(SheetShift shift)
    {
        var (first, last) = Axis(Block);
        if (!shift.Delete)
        {
            return first < shift.At &&
                   shift.At <= last;
        }

        var (firstFilled, lastFilled) = Axis(Filled);
        return first <= shift.Last &&
               last >= shift.At &&
               (firstFilled < shift.At || lastFilled > shift.Last);

        (int First, int Last) Axis(SheetRange range)
        {
            if (shift.Rows)
            {
                return (range.FirstRow, range.LastRow);
            }

            return (range.FirstColumn, range.LastColumn);
        }
    }

    /// <summary>
    /// Whether some of the table would be cut and the rest left. The corner of a table of one input holds
    /// nothing of it.
    /// </summary>
    public bool IsDividedBy(CellMove move)
    {
        var cut = Block.Intersect(move.From);
        var corner = new SheetRange(Block.FirstRow, Block.FirstColumn, Block.FirstRow, Block.FirstColumn);
        return !cut.IsEmpty &&
               cut != Block &&
               (cut != corner || formula.DataTable2D?.Value == true);
    }

    /// <summary>Whether cells would be pasted over some of those it fills and not over the rest.</summary>
    public bool IsPastedInto(CellMove move)
    {
        var over = Filled.Intersect(move.Landing);
        return !over.IsEmpty &&
               over != Filled;
    }

    public void Shift(SheetShift shift)
    {
        formula.Reference = shift.Reference(formula.Reference?.Value) ?? formula.Reference?.Value;
        MoveInputs(_ => shift.Reference(_));
    }

    /// <summary>
    /// The inputs once cells have been cut and pasted; those the table fills are moved with the cell its
    /// formula is in.
    /// </summary>
    /// <param name="move">The cut.</param>
    /// <param name="source">Whether the table is on the sheet cut from.</param>
    /// <param name="target">Whether it is on the sheet pasted on.</param>
    public void Move(CellMove move, bool source, bool target)
    {
        var leaves = source &&
                     !move.SameSheet &&
                     Filled.Intersect(move.From) == Filled;
        MoveInputs(_ =>
        {
            if (CellReference.ParseRange(_) is not { } input)
            {
                return _;
            }

            var goes = source &&
                       input.Intersect(move.From) == input;
            if (goes)
            {
                input = move.Moved(input);
            }
            else if (target &&
                     input.Intersect(move.Landing) == input)
            {
                return null;
            }

            if ((goes && !move.SameSheet) != leaves)
            {
                return null;
            }

            return CellReference.Format(input.FirstColumn, input.FirstRow);
        });
    }

    // Each input moved, or marked as gone where it is null.
    void MoveInputs(Func<string, string?> moved)
    {
        if (formula.R1?.Value is { } first &&
            formula.Input1Deleted?.Value != true)
        {
            if (moved(first) is { } at)
            {
                formula.R1 = at;
            }
            else
            {
                formula.Input1Deleted = true;
            }
        }

        if (formula.R2?.Value is { } second &&
            formula.Input2Deleted?.Value != true)
        {
            if (moved(second) is { } at)
            {
                formula.R2 = at;
            }
            else
            {
                formula.Input2Deleted = true;
            }
        }
    }
}
