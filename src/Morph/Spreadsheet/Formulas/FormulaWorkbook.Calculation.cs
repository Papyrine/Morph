// Working every formula out: the order they are worked out in, and each one's result.
sealed partial class FormulaWorkbook
{
    const int onDemandDepth = 64;
    const int nameDepth = 16;

    // How deep Excel goes into a LAMBDA that asks itself before it gives the formula up.
    const int lambdaDepth = 4096;

    // And how deep there is room for in a browser, whose one thread has a small stack.
    const int browserDepth = 128;

    int depth;

    // The array formulas that fill a block of cells, which their results are laid over. One that fills its own
    // alone is found by its column as any other is, and there can be one in every row: Excel writes a formula
    // that could have come to an array as one.
    List<FormulaCell> arrayMasters = [];

    /// <summary>What has been learnt of the ranges formulas read, since the workbook was last worked out.</summary>
    internal RangeMemory Memory => memory ??= new(this);

    RangeMemory? memory;

    /// <summary>
    /// Whether anything is remembered of a range (<see cref="RangeMemory"/>). Off, every formula reads every
    /// range through, which gives the same values: the tests see that it does.
    /// </summary>
    internal bool Remembers { get; init; } = true;

    /// <summary>What is in a cell now, its formula worked out first if it has not been yet.</summary>
    public FormulaValue Value(int sheet, int row, int column, FormulaEvaluator? reader = null)
    {
        if (sheet < 0 ||
            sheet >= sheets.Count ||
            sheets[sheet].Find(row, column) is not { } cell)
        {
            return FormulaValue.Blank;
        }

        return Value(cell, reader);
    }

    /// <summary>As the other <see cref="Value(int, int, int, FormulaEvaluator?)"/>, for a cell already found.</summary>
    public FormulaValue Value(FormulaCell cell, FormulaEvaluator? reader)
    {
        if (cell.State == CellState.Pending &&
            depth < onDemandDepth)
        {
            Compute(cell);
        }

        if (reader != null &&
            cell.Volatile)
        {
            reader.Volatile = true;
        }

        return cell.Value;
    }

    // Every formula once, those that fill cells filling those they have been given (Recalculate).
    void WorkOut()
    {
        NeedsExcel = false;
        arrayMasters = [];
        Memory.Forget();
        var formulas = new List<FormulaCell>();
        foreach (var sheet in sheets)
        {
            foreach (var cell in sheet.Cells)
            {
                cell.State = CellState.Computed;
                if (!cell.HasFormula)
                {
                    continue;
                }

                if (cell.Fixed)
                {
                    cell.Value = cell.Cached;
                    NeedsExcel = true;
                    continue;
                }

                cell.State = CellState.Pending;
                cell.Unsupported = false;
                cell.Volatile = false;
                cell.Node = Parse(cell.Formula!);
                cell.Subtotal = cell.Node != null && CallsSubtotal(cell.Node);
                formulas.Add(cell);
                if (cell.ArrayRange is { } block &&
                    !IsOwn(cell, block))
                {
                    arrayMasters.Add(cell);
                }
            }

            sheet.FindFormulas();
        }

        var order = Ordered(formulas);
        foreach (var column in sheets.SelectMany(_ => _.FormulaColumns))
        {
            column.Restart();
        }

        foreach (var cell in order)
        {
            Compute(cell);
        }
    }

    // The formulas in the order they can be worked out in: each after the formulas it reads. A formula is
    // done here once it has been reached, so what one reads that others have read before it is passed over
    // and not gone through again.
    List<FormulaCell> Ordered(List<FormulaCell> formulas)
    {
        var order = new List<FormulaCell>(formulas.Count);
        var stack = new Stack<FormulaReading>();
        foreach (var root in formulas)
        {
            if (!Reach(root))
            {
                continue;
            }

            stack.Push(Read(root));
            while (stack.TryPeek(out var reading))
            {
                if (NextRead(reading) is { } read)
                {
                    Reach(read);
                    stack.Push(Read(read));
                    continue;
                }

                order.Add(reading.Cell);
                stack.Pop();
            }
        }

        return order;
    }

    FormulaColumn ColumnOf(FormulaCell cell) =>
        sheets[cell.Sheet].Column(cell.Column)!;

    // Marks a formula reached; false when it had been.
    bool Reach(FormulaCell cell)
    {
        var column = ColumnOf(cell);
        if (column.IsDone(cell))
        {
            return false;
        }

        column.Done(cell);
        return true;
    }

    // What a formula reads, as far as can be told without working it out.
    FormulaReading Read(FormulaCell cell)
    {
        IEnumerable<FormulaArea> areas = [];
        if (cell.Node is { } node)
        {
            areas = new FormulaEvaluator(this, cell.Sheet, cell.Row, cell.Column).Areas(node);
        }

        return new(cell, areas.GetEnumerator());
    }

    // The next formula a formula reads that has not been reached: down each column of each area it reads.
    FormulaCell? NextRead(FormulaReading reading)
    {
        while (true)
        {
            if (reading.Area is { } area)
            {
                var columns = sheets[area.Sheet].FormulaColumns;
                for (; reading.Column < columns.Count && columns[reading.Column].Number <= area.LastColumn; reading.Column++)
                {
                    if (columns[reading.Column].ToDo(area.FirstRow, area.LastRow) is { } cell)
                    {
                        return cell;
                    }
                }

                // A cell of an array formula's block is the formula's, which writes it.
                sheets[area.Sheet].RowsRead += arrayMasters.Count;
                foreach (var master in arrayMasters)
                {
                    if (master.Sheet == area.Sheet &&
                        master.ArrayRange is { } block &&
                        block.FirstRow <= area.LastRow &&
                        block.LastRow >= area.FirstRow &&
                        block.FirstColumn <= area.LastColumn &&
                        block.LastColumn >= area.FirstColumn &&
                        !ColumnOf(master).IsDone(master))
                    {
                        return master;
                    }
                }
            }

            if (!reading.Areas.MoveNext())
            {
                return null;
            }

            reading.Area = reading.Areas.Current;
            reading.Column = FormulaSheet.From(sheets[reading.Areas.Current.Sheet].FormulaColumns, reading.Areas.Current.FirstColumn);
        }
    }

    /// <summary>
    /// Works out the formulas in an area that are still to be, which the order leaves only where a formula
    /// reads what could not be told ahead of time. False when one cannot be: it is the formula being worked
    /// out, or reads it, or is too deep. Then a cell has to be read for what it holds at the moment it is,
    /// and nothing remembered of it.
    /// </summary>
    public bool Settle(FormulaArea area)
    {
        if (area.Sheet < 0 ||
            area.Sheet >= sheets.Count)
        {
            return true;
        }

        while (ToDo(area) is { } next)
        {
            if (next.State != CellState.Pending ||
                depth >= onDemandDepth)
            {
                return false;
            }

            Compute(next);
        }

        return true;
    }

    // The highest formula in an area that is still to be worked out.
    FormulaCell? ToDo(FormulaArea area)
    {
        var columns = sheets[area.Sheet].FormulaColumns;
        FormulaCell? next = null;
        for (var index = FormulaSheet.From(columns, area.FirstColumn); index < columns.Count && columns[index].Number <= area.LastColumn; index++)
        {
            if (columns[index].ToDo(area.FirstRow, area.LastRow) is { } cell &&
                (next == null || cell.Row < next.Row))
            {
                next = cell;
            }
        }

        return next;
    }

    /// <summary>
    /// The last row until which an area is worked out already, were it to go on down to the last row there is.
    /// Nothing is worked out for it, as <see cref="Settle"/> does: which formula comes first says what formulas
    /// that read one another come to.
    /// </summary>
    public int SettledTo(FormulaArea area)
    {
        if (area.Sheet < 0 ||
            area.Sheet >= sheets.Count)
        {
            return 0;
        }

        var last = sheets[area.Sheet].MaxRow;
        return ToDo(area with {LastRow = last})?.Row - 1 ?? last;
    }

    /// <summary>Whether an area is worked out already.</summary>
    public bool IsSettled(FormulaArea area) =>
        area.Sheet >= 0 &&
        area.Sheet < sheets.Count &&
        ToDo(area) == null;

    void Compute(FormulaCell cell)
    {
        if (cell.State != CellState.Pending)
        {
            return;
        }

        cell.State = CellState.Computing;
        depth++;
        try
        {
            if (cell.Node == null)
            {
                // A formula that cannot be read keeps the value Excel gave it.
                cell.Unsupported = true;
                cell.Value = cell.Cached;
                NeedsExcel = true;
                return;
            }

            var evaluator = new FormulaEvaluator(this, cell.Sheet, cell.Row, cell.Column)
            {
                ArrayFormula = cell.ArrayRange != null,
                Spills = cell.Dynamic || cell.ArrayRange is { } filled && !IsOwn(cell, filled)
            };
            FormulaValue result;
            try
            {
                result = evaluator.EvaluateCell(cell.Node);
                if (cell.ArrayRange is { } block)
                {
                    result = evaluator.Arrayed(result);

                    // What the engine cannot work out leaves the cells it fills as they are.
                    if (!evaluator.Unsupported)
                    {
                        Fill(cell, block, result, evaluator);
                    }
                }

                result = evaluator.Final(result);
            }
            catch (Exception)
            {
                // A formula the engine trips over keeps the value Excel gave it, rather than costing the
                // reader the edit.
                evaluator.Unsupported = true;
                result = cell.Cached;
            }

            cell.Volatile = evaluator.Volatile;
            if (evaluator.Unsupported)
            {
                cell.Unsupported = true;
                cell.Value = cell.Cached;
                NeedsExcel = true;
                if (cell.Kept is { } kept)
                {
                    Spill(cell, kept);
                }
            }
            else
            {
                cell.Value = result;
            }

            if (cell.IsBlocked &&
                cell.Extent != (1, 1))
            {
                cell.Value = FormulaValue.FromError(FormulaError.Spill);
            }
        }
        finally
        {
            depth--;
            cell.State = CellState.Computed;
            ColumnOf(cell).WorkedOut(cell);
        }
    }

    // Whether an array formula fills no cell but the one it is in.
    static bool IsOwn(FormulaCell master, SheetRange block) =>
        block.FirstRow == master.Row &&
        block.LastRow == master.Row &&
        block.FirstColumn == master.Column &&
        block.LastColumn == master.Column;

    void Fill(FormulaCell master, SheetRange block, FormulaValue result, FormulaEvaluator evaluator)
    {
        if (!master.Dynamic)
        {
            Spread(master, block, result);
            return;
        }

        master.Extent = evaluator.Extent(result);
        if (result.IsArray)
        {
            Spill(master, result.Array);
        }
    }

    // An array formula's result laid over its block: each cell its value, #N/A where the result is smaller.
    void Spread(FormulaCell master, SheetRange block, FormulaValue result)
    {
        if (IsOwn(master, block))
        {
            return;
        }

        // It writes cells that some formula may have read before it, reached through OFFSET or INDIRECT.
        Memory.Forget();
        var values = result.IsArray
            ? result.Array
            : new[,]
            {
                {
                    result
                }
            };
        var rows = values.GetLength(0);
        var columns = values.GetLength(1);
        for (var row = block.FirstRow; row <= block.LastRow; row++)
        {
            for (var column = block.FirstColumn; column <= block.LastColumn; column++)
            {
                if (row == master.Row &&
                    column == master.Column)
                {
                    continue;
                }

                // One row is repeated down the block, one column across it, and one value all over it.
                var r = rows == 1 ? 0 : row - block.FirstRow;
                var c = columns == 1 ? 0 : column - block.FirstColumn;
                var value = FormulaValue.FromError(FormulaError.NotAvailable);
                if (r < rows &&
                    c < columns)
                {
                    value = values[r, c];
                }

                var member = sheets[master.Sheet].Add(row, column);
                member.Value = Cellular(value);
            }
        }
    }

    // What a cell holds of a value: a blank result is a zero, as =A1 of an empty A1 shows.
    static FormulaValue Cellular(FormulaValue value)
    {
        if (value.IsBlank)
        {
            return FormulaValue.FromNumber(0);
        }

        return value.Lambda == null ? value : FormulaValue.FromError(FormulaError.Calc);
    }

    static bool CallsSubtotal(FormulaNode node) =>
        node switch
        {
            CallNode {Name: "SUBTOTAL" or "AGGREGATE"} => true,
            CallNode call => call.Arguments.Any(CallsSubtotal),
            UnaryNode unary => CallsSubtotal(unary.Operand),
            PercentNode percent => CallsSubtotal(percent.Operand),
            BinaryNode binary => CallsSubtotal(binary.Left) || CallsSubtotal(binary.Right),
            InvokeNode invoke => CallsSubtotal(invoke.Function) || invoke.Arguments.Any(CallsSubtotal),
            _ => false
        };

    // Guards a defined name that names itself, directly or through another.
    internal bool EnterName()
    {
        if (depth >= nameDepth + onDemandDepth)
        {
            return false;
        }

        depth++;
        return true;
    }

    internal void LeaveName() =>
        depth--;

    // How many LAMBDAs the part being worked out is within.
    int lambdas;

    /// <summary>
    /// Goes into a LAMBDA, which one that goes along a text or a list does for every place in it. False where it is as
    /// deep as Excel goes, and <paramref name="noRoom"/> where Excel would go on and there is no room to.
    /// </summary>
    internal bool EnterLambda(out bool noRoom)
    {
        noRoom = lambdas >= browserDepth && OperatingSystem.IsBrowser();
        if (noRoom ||
            lambdas >= lambdaDepth)
        {
            return false;
        }

        lambdas++;
        return true;
    }

    internal void LeaveLambda() =>
        lambdas--;
}
