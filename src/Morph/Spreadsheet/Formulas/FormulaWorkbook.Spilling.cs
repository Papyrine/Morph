// Formulas that fill as many cells as they come to, from their own on (spilling). How many is known once one is worked
// out, and other formulas read the cells it fills, so the workbook is worked out with each filling what it last did,
// and again where one has come to more or fewer.
sealed partial class FormulaWorkbook
{
    // How often that is, for formulas whose size goes by what they themselves fill.
    const int mostRounds = 8;

    List<FormulaCell> spilling = [];
    (int Row, int Column) reserved;

    /// <summary>Works out every formula in the workbook again.</summary>
    public void Recalculate()
    {
        FindSpilling();
        for (var round = 1;; round++)
        {
            Reserve();
            WorkOut();
            if (round == mostRounds ||
                !LayOut())
            {
                return;
            }
        }
    }

    /// <summary>
    /// The cells that the formula of a cell fills, <c>A1#</c>: its own alone where it fills no other, or could not.
    /// Null for a cell with no formula.
    /// </summary>
    public FormulaArea? Filled(int sheet, int row, int column, FormulaEvaluator reader)
    {
        if (Cell(sheet, row, column) is not {HasFormula: true} cell)
        {
            return null;
        }

        Value(cell, reader);
        if (cell.ArrayRange is { } block)
        {
            return new(sheet, block.FirstRow, block.FirstColumn, block.LastRow, block.LastColumn);
        }

        return FormulaArea.Cell(sheet, row, column);
    }

    void FindSpilling()
    {
        spilling = [];
        foreach (var cell in sheets.SelectMany(_ => _.Cells))
        {
            if (cell is not {Dynamic: true, HasFormula: true, Fixed: false, ArrayRange: { } block})
            {
                continue;
            }

            cell.Extent = (block.RowCount, block.ColumnCount);
            cell.Kept = IsOwn(cell, block) ? null : ValuesIn(cell.Sheet, block);
            spilling.Add(cell);
        }

        // One that fills cells keeps them from one that has yet to, as one typed later comes to #SPILL! in Excel.
        spilling = [.. spilling.OrderBy(_ => _.Extent == (1, 1))];
        LayOut();
    }

    // What is in the cells of a block, as far down as there is anything in it.
    FormulaValue[,] ValuesIn(int sheet, SheetRange block)
    {
        var last = Math.Max(block.FirstRow, Math.Min(block.LastRow, sheets[sheet].MaxRow));
        var values = new FormulaValue[last - block.FirstRow + 1, block.ColumnCount];
        foreach (var cell in sheets[sheet].In(block.FirstRow, block.FirstColumn, last, block.LastColumn))
        {
            values[cell.Row - block.FirstRow, cell.Column - block.FirstColumn] = cell.Value;
        }

        return values;
    }

    // Gives each formula the cells that what it came to needs; whether any has others than it had.
    bool LayOut()
    {
        var changed = false;
        var taken = new List<(int Sheet, SheetRange Block)>();
        foreach (var cell in spilling)
        {
            var block = new SheetRange(cell.Row, cell.Column, cell.Row, cell.Column);
            var isBlocked = false;
            if (cell.Extent != (1, 1))
            {
                if (Room(cell, taken) is { } room)
                {
                    block = room;
                    taken.Add((cell.Sheet, room));
                }
                else
                {
                    isBlocked = true;
                }
            }

            changed |= block != cell.ArrayRange ||
                       isBlocked != cell.IsBlocked;
            cell.ArrayRange = block;
            cell.IsBlocked = isBlocked;
        }

        return changed;
    }

    // The cells a formula is to fill; null where something is in the way, for which Excel shows #SPILL!: the sheet's
    // edge, a cell with anything in it, merged cells and a table, its own cell's too, and what another one fills.
    SheetRange? Room(FormulaCell cell, List<(int Sheet, SheetRange Block)> taken)
    {
        var block = new SheetRange(
            cell.Row,
            cell.Column,
            cell.Row + cell.Extent.Rows - 1,
            cell.Column + cell.Extent.Columns - 1);
        var sheet = sheets[cell.Sheet];
        if (block.LastRow > CellReference.MaxRow ||
            block.LastColumn > CellReference.MaxColumn ||
            taken.Exists(_ => _.Sheet == cell.Sheet && _.Block.Overlaps(block)) ||
            sheet.Merges.Exists(_ => _.Overlaps(block)) ||
            Tables.Any(_ => _.Sheet == cell.Sheet && _.Range.Overlaps(block)))
        {
            return null;
        }

        foreach (var other in sheet.In(block.FirstRow, block.FirstColumn, block.LastRow, block.LastColumn))
        {
            if (other != cell &&
                other.SpilledFrom == null)
            {
                return null;
            }
        }

        return block;
    }

    // Empties the cells that formulas filled, and makes those they are to fill. They are there before anything is
    // worked out, so that none comes between the cells of a range as it is read.
    void Reserve()
    {
        foreach (var sheet in sheets)
        {
            sheet.ForgetSpilled();
        }

        // As it is before any cell is made, which can move it.
        reserved = (MaxRow, MaxColumn);
        foreach (var cell in spilling)
        {
            var block = Reserved(cell.ArrayRange!.Value);
            for (var row = block.FirstRow; row <= block.LastRow; row++)
            {
                for (var column = block.FirstColumn; column <= block.LastColumn; column++)
                {
                    if (row != cell.Row ||
                        column != cell.Column)
                    {
                        sheets[cell.Sheet].Add(row, column).SpilledFrom = cell;
                    }
                }
            }
        }
    }

    // Of a block to the sheet's edge, as A:A*1 fills, the rows and columns that something is in.
    SheetRange Reserved(SheetRange block) =>
        block with
        {
            LastRow = block.LastRow == CellReference.MaxRow ? Math.Max(block.FirstRow, Math.Min(block.LastRow, reserved.Row)) : block.LastRow,
            LastColumn = block.LastColumn == CellReference.MaxColumn ? Math.Max(block.FirstColumn, Math.Min(block.LastColumn, reserved.Column)) : block.LastColumn
        };

    // What a formula came to put in the cells it fills.
    void Spill(FormulaCell master, FormulaValue[,] values)
    {
        if (master.ArrayRange is not { } block ||
            IsOwn(master, block))
        {
            return;
        }

        if (Reserved(block) != block)
        {
            // Excel fills the rest.
            NeedsExcel = true;
        }

        Memory.Forget();
        for (var row = 0; row < Math.Min(block.RowCount, values.GetLength(0)); row++)
        {
            for (var column = 0; column < Math.Min(block.ColumnCount, values.GetLength(1)); column++)
            {
                if (sheets[master.Sheet].Find(master.Row + row, master.Column + column) is { } member &&
                    member.SpilledFrom == master)
                {
                    member.Value = Cellular(values[row, column]);
                }
            }
        }
    }
}
