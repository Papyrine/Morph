// What there is to say of the workbook, its sheets and its cells: CELL, INFO, SHEET, SHEETS and AREAS.
static partial class FormulaFunctions
{
    static void RegisterWorkbook(Action<FormulaFunction> add)
    {
        add(Placed(new("CELL", 1, 2, CellInfo)));
        add(Placed(new("INFO", 1, 1, WorkbookInfo)) with
        {
            Volatile = true
        });
        add(Placed(new("SHEET", 0, 1, SheetNumber)));
        add(Placed(new("SHEETS", 0, 1, SheetCount)));
        add(Taking(new("AREAS", 1, 1, _ => _.Raw(0) is {IsError: true} error ? error : Number(1)), ArgumentKind.Cells));
    }

    // Where a cell is and what is in it. How it looks, which file it is in, and the cell last changed, which is meant
    // where none is given, are left to Excel.
    static FormulaValue CellInfo(FunctionArguments args)
    {
        var kind = args.Text(0);
        if (kind.IsError)
        {
            return kind;
        }

        var name = kind.Text.ToLowerInvariant();
        if (name is "color" or "filename" or "format" or "parentheses" or "prefix" or "protect" or "width" ||
            args.Count < 2)
        {
            args.Evaluator.Unsupported = true;
            return Error(FormulaError.Value);
        }

        var given = args.Raw(1);
        if (given.IsError)
        {
            return given;
        }

        if (!given.IsReference)
        {
            return Error(FormulaError.Value);
        }

        var evaluator = args.Evaluator;
        var area = given.Area;
        switch (name)
        {
            case "address":
                // That of another sheet has the file's name in it.
                evaluator.Unsupported |= area.Sheet != evaluator.Sheet;
                return FormulaValue.FromText($"${CellReference.Format(area.FirstColumn, 1)[..^1]}${area.FirstRow}");
            case "col":
                return Number(area.FirstColumn);
            case "row":
                return Number(area.FirstRow);
            case "sheet":
                // Not which it is, as SHEET says: 1 of any.
                return Number(1);
        }

        var value = evaluator.CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
        return name switch
        {
            "contents" => value.IsBlank ? Number(0) : value,
            "type" => FormulaValue.FromText(value.IsBlank ? "b" : value.IsText ? "l" : "v"),
            _ => Error(FormulaError.Value)
        };
    }

    // What there is to know without the machine Excel is on, its folders and its version of Windows.
    static FormulaValue WorkbookInfo(FunctionArguments args)
    {
        var kind = args.Text(0);
        if (kind.IsError)
        {
            return kind;
        }

        switch (kind.Text.ToLowerInvariant())
        {
            case "recalc":
                return FormulaValue.FromText(args.Evaluator.Book.IsManual ? "Manual" : "Automatic");
            case "release":
                return FormulaValue.FromText("16.0");
            case "system":
                return FormulaValue.FromText("pcdos");
            case "memavail" or "memused" or "totmem":
                return Error(FormulaError.NotAvailable);
            case "directory" or "numfile" or "origin" or "osversion":
                args.Evaluator.Unsupported = true;
                break;
        }

        return Error(FormulaError.Value);
    }

    // A sheet's place among them, by a cell of it or by its name.
    static FormulaValue SheetNumber(FunctionArguments args)
    {
        if (args.Count == 0)
        {
            return Number(args.Evaluator.Sheet + 1);
        }

        var given = args.Raw(0);
        if (given.IsReference)
        {
            return Number(given.Area.Sheet + 1);
        }

        if (given.IsError)
        {
            return given;
        }

        var index = given.IsText ? args.Evaluator.Book.SheetIndex(given.Text) : -1;
        return index < 0 ? Error(FormulaError.NotAvailable) : Number(index + 1);
    }

    static FormulaValue SheetCount(FunctionArguments args)
    {
        if (args.Count == 0)
        {
            return Number(args.Evaluator.Book.SheetCount);
        }

        var given = args.Raw(0);
        return given.IsReference ? Number(1) : given.IsError ? given : Error(FormulaError.NotAvailable);
    }
}
