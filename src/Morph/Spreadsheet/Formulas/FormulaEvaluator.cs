/// <summary>
/// Works out one formula, in the cell it is in: references resolve against that cell's sheet, <c>[#This
/// Row]</c> against its row, and a range where one value is wanted is narrowed to the cell's own row or
/// column (implicit intersection) — unless the formula is an array formula, or the range is an argument
/// of a function that takes arrays (SUMPRODUCT), where an operation over ranges is worked cell by cell
/// (<see cref="ArrayWork"/>).
/// </summary>
sealed partial class FormulaEvaluator(FormulaWorkbook book, int sheet, int row, int column)
{
    public FormulaWorkbook Book { get; } = book;

    public int Sheet { get; } = sheet;

    public int Row { get; } = row;

    public int Column { get; } = column;

    /// <summary>Set for an array formula (<c>t="array"</c>), where every operation works cell by cell.</summary>
    public bool ArrayFormula
    {
        get;
        init
        {
            field = value;
            Work = value ? ArrayWork.All : ArrayWork.None;
        }
    }

    /// <summary>Whether a function was met that the engine has not got.</summary>
    public bool Unsupported { get; set; }

    /// <summary>Whether a LAMBDA asked itself deeper than Excel goes, which makes the whole formula <c>#NUM!</c>.</summary>
    public bool TooDeep { get; private set; }

    /// <summary>Whether the result rests on TODAY, NOW, RAND or the like.</summary>
    public bool Volatile { get; set; }

    /// <summary>Counts rows gone through without the sheet knowing of it (<see cref="FormulaSheet.RowsRead"/>).</summary>
    public void WentThrough(long rows) =>
        Book.Sheets[Sheet].RowsRead += rows;

    /// <summary>Whether an operation over ranges is worked cell by cell here.</summary>
    public bool ArrayMode => Work != ArrayWork.None;

    public FormulaValue Evaluate(FormulaNode node)
    {
        switch (node)
        {
            case NumberNode number:
                return FormulaValue.FromNumber(number.Value);
            case TextNode text:
                return FormulaValue.FromText(text.Value);
            case BooleanNode boolean:
                return FormulaValue.FromBoolean(boolean.Value);
            case ErrorNode error:
                return FormulaValue.FromError(error.Error);
            case ArrayNode array:
                return FormulaValue.FromArray(array.Values);
            case MissingNode:
                return FormulaValue.Blank;
            case ReferenceNode reference:
                return Resolve(reference.Reference);
            case NameNode name:
                return Name(name);
            case StructuredNode structured:
                return Structured(structured);
            case UnaryNode unary:
                return Unary(unary);
            case PercentNode percent:
                return Map(Operand(percent.Operand), _ => Arithmetic(_, FormulaValue.FromNumber(100), "/"));
            case BinaryNode binary:
                return Binary(binary);
            case CallNode call:
                return Call(call);
            case InvokeNode invoke:
                return Invoke(Evaluate(invoke.Function), invoke.Arguments);
            case ValueNode known:
                return known.Value;
            default:
                return FormulaValue.FromError(FormulaError.Value);
        }
    }

    /// <summary>
    /// A cell's whole formula worked out. One that ends on a <c>+</c> or a <c>-</c> is 0 where the two sides
    /// all but cancel (<see cref="Cancelled"/>), so <c>=0.1+0.2-0.3</c> is 0; what is in brackets or in a
    /// function is not, and nor is what is compared.
    /// </summary>
    public FormulaValue EvaluateCell(FormulaNode node)
    {
        if (node is not BinaryNode
            {
                Operator: "+" or "-",
                Bracketed: false
            } binary)
        {
            return Evaluate(node);
        }

        var left = Operand(binary.Left);
        var right = Operand(binary.Right);
        if (left.IsArray ||
            right.IsArray)
        {
            return Pairwise(left, right, (l, r) => Arithmetic(l, r, binary.Operator));
        }

        var result = Arithmetic(left, right, binary.Operator);
        if (!result.IsNumber)
        {
            return result;
        }

        return FormulaValue.FromNumber(
            Cancelled(
                FormulaCoercion.ToNumber(left, Book.DateReading).Number,
                FormulaCoercion.ToNumber(right, Book.DateReading).Number,
                result.Number));
    }

    /// <summary>
    /// What is left of two numbers added: nothing where it is under 2^-49 of the larger one's power of
    /// two, which Excel takes for the error of the sum and not a difference. (1+7*2^-52)-1 is 0 and
    /// (1+8*2^-52)-1 is 1.78E-15.
    /// </summary>
    public static double Cancelled(double left, double right, double sum)
    {
        if (sum == 0)
        {
            return 0;
        }

        var larger = Math.Max(Math.Abs(left), Math.Abs(right));
        if (Math.Abs(sum) < Math.ScaleB(1, Math.ILogB(larger) - 49))
        {
            return 0;
        }

        return sum;
    }

    /// <summary>What a formula's result puts in its cell: one value, a blank one being 0.</summary>
    public FormulaValue Final(FormulaValue value)
    {
        if (TooDeep)
        {
            return FormulaValue.FromError(FormulaError.Number);
        }

        // The ranges of OFFSET(A1,{0,1},0) are no values to fill cells with.
        if (value.IsReferences &&
            Spills)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        var scalar = Scalar(value);
        if (scalar.IsBlank)
        {
            return FormulaValue.FromNumber(0);
        }

        // =LAMBDA(x,x+1), a function that nothing asks.
        if (scalar.Lambda != null)
        {
            return FormulaValue.FromError(FormulaError.Calc);
        }

        return scalar;
    }

    /// <summary>An array formula's result as an array: a range read whole, and for each of several ranges #VALUE!.</summary>
    public FormulaValue Arrayed(FormulaValue value)
    {
        if (value.IsReference)
        {
            return FormulaValue.FromArray(Values(value.Area));
        }

        if (value.IsReferences &&
            Spills)
        {
            return Map(FormulaValue.FromArray(value.Array), _ => FormulaValue.FromError(FormulaError.Value));
        }

        return value;
    }

    // References

    FormulaValue Resolve(FormulaReference reference)
    {
        if (reference.Shape == ReferenceShape.Invalid)
        {
            return FormulaValue.FromError(FormulaError.Reference);
        }

        var index = Sheet;
        if (reference.Sheet is { } name)
        {
            index = Book.SheetIndex(name);
            if (index < 0)
            {
                // Jan:Mar!A1, the same cells of several sheets: Excel's value is kept.
                Unsupported |= name.Contains(':');
                return FormulaValue.FromError(FormulaError.Reference);
            }
        }

        var (firstRow, firstColumn, lastRow, lastColumn) = reference.Bounds;
        return FormulaValue.FromArea(new(index, firstRow, firstColumn, lastRow, lastColumn));
    }

    FormulaValue Name(NameNode node)
    {
        var on = Sheet;
        if (node.Sheet is { } sheetName)
        {
            on = Book.SheetIndex(sheetName);
            if (on < 0)
            {
                return FormulaValue.FromError(FormulaError.Reference);
            }
        }
        else if (Given(node.Name) is { } given)
        {
            return given.Value;
        }

        if (Book.Name(on, node.Name) is { } formula)
        {
            if (Book.Parse(formula) is not { } parsed ||
                !Book.EnterName())
            {
                return FormulaValue.FromError(FormulaError.Name);
            }

            // A defined name is worked as an array formula is, whatever cell reads it: wedding-invitation-
            // tracker's TotalAttending, SUM(IF(tblInvites[RSVP]="Yes", tblInvites['# IN PARTY])), sums the
            // rows that say Yes (17), where narrowed to the reading cell's row it summed them all (20).
            names++;
            try
            {
                using (Enter(ArrayWork.All))
                {
                    return EvaluateAlone(parsed);
                }
            }
            finally
            {
                names--;
                Book.LeaveName();
            }
        }

        // A table's name alone is its data, as Table1 reads Table1[].
        if (node.Sheet == null &&
            Book.Table(node.Name) is { } table)
        {
            return Structured(new(table.Name, new(StructuredItems.Data, null, null)));
        }

        if (node.Sheet == null &&
            FunctionGiven(node.Name) is { } function)
        {
            return function;
        }

        return FormulaValue.FromError(FormulaError.Name);
    }

    FormulaValue Structured(StructuredNode node)
    {
        if (Area(node) is { } area)
        {
            return FormulaValue.FromArea(area);
        }

        if ((node.Specifier.Items & StructuredItems.ThisRow) != 0)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        return FormulaValue.FromError(FormulaError.Reference);
    }

    FormulaArea? Area(StructuredNode node)
    {
        var table = node.Table.Length == 0 ? Book.TableAt(Sheet, Row, Column) : Book.Table(node.Table);
        if (table == null)
        {
            return null;
        }

        var spec = node.Specifier;
        var range = table.Range;
        int firstRow;
        int lastRow;
        var items = spec.Items;
        if ((items & StructuredItems.ThisRow) != 0)
        {
            if (Row < table.FirstDataRow ||
                Row > table.LastDataRow ||
                Sheet != table.Sheet)
            {
                return null;
            }

            firstRow = Row;
            lastRow = Row;
        }
        else if ((items & StructuredItems.All) != 0)
        {
            firstRow = range.FirstRow;
            lastRow = range.LastRow;
        }
        else
        {
            firstRow = int.MaxValue;
            lastRow = int.MinValue;
            if ((items & StructuredItems.Headers) != 0)
            {
                if (table.HeaderRows == 0)
                {
                    return null;
                }

                firstRow = Math.Min(firstRow, range.FirstRow);
                lastRow = Math.Max(lastRow, range.FirstRow + table.HeaderRows - 1);
            }

            if ((items & StructuredItems.Data) != 0)
            {
                firstRow = Math.Min(firstRow, table.FirstDataRow);
                lastRow = Math.Max(lastRow, table.LastDataRow);
            }

            if ((items & StructuredItems.Totals) != 0)
            {
                if (table.TotalsRows == 0)
                {
                    return null;
                }

                firstRow = Math.Min(firstRow, range.LastRow - table.TotalsRows + 1);
                lastRow = Math.Max(lastRow, range.LastRow);
            }

            if (lastRow < firstRow)
            {
                return null;
            }
        }

        var firstColumn = range.FirstColumn;
        var lastColumn = range.LastColumn;
        if (spec.FirstColumn is { } first)
        {
            var from = table.ColumnIndex(first);
            var to = table.ColumnIndex(spec.LastColumn ?? first);
            if (from < 0 ||
                to < 0)
            {
                return null;
            }

            firstColumn = range.FirstColumn + Math.Min(from, to);
            lastColumn = range.FirstColumn + Math.Max(from, to);
        }

        return new(table.Sheet, firstRow, firstColumn, lastRow, lastColumn);
    }

    /// <summary>
    /// The areas a formula reads, as far as they can be known without working it out, which is what
    /// orders the workbook's formulas (<see cref="FormulaWorkbook.Recalculate"/>).
    /// </summary>
    public IEnumerable<FormulaArea> Areas(FormulaNode node)
    {
        var pending = new Stack<FormulaNode>();
        pending.Push(node);
        var names = 0;
        while (pending.Count > 0)
        {
            switch (pending.Pop())
            {
                case ReferenceNode reference:
                    if (Resolve(reference.Reference) is {IsReference: true} resolved)
                    {
                        yield return resolved.Area;
                    }

                    break;
                case StructuredNode structured:
                    if (Area(structured) is { } area)
                    {
                        yield return area;
                    }

                    break;
                case NameNode {Sheet: null, Name: var given} when Given(given) is { } known:
                    if (known.Value.IsReference)
                    {
                        yield return known.Value.Area;
                    }

                    break;
                case NameNode name:
                    var on = name.Sheet is { } sheetName ? Book.SheetIndex(sheetName) : Sheet;
                    if (names++ < 64 &&
                        Book.Name(on, name.Name) is { } formula &&
                        Book.Parse(formula) is { } parsed)
                    {
                        pending.Push(parsed);
                    }
                    else if (name.Sheet == null &&
                             Book.Table(name.Name) is { } table)
                    {
                        pending.Push(new StructuredNode(table.Name, new(StructuredItems.Data, null, null)));
                    }

                    break;
                case UnaryNode unary:
                    pending.Push(unary.Operand);
                    break;
                case PercentNode percent:
                    pending.Push(percent.Operand);
                    break;
                case BinaryNode binary:
                    pending.Push(binary.Left);
                    pending.Push(binary.Right);
                    break;
                case CallNode call:
                    // One that is a defined name, whose LAMBDA can read cells itself.
                    if (!FormulaFunctions.TryGet(call.Name, out _))
                    {
                        pending.Push(new NameNode(null, call.Name));
                    }

                    foreach (var argument in call.Arguments)
                    {
                        pending.Push(argument);
                    }

                    break;
                case InvokeNode invoke:
                    pending.Push(invoke.Function);
                    foreach (var argument in invoke.Arguments)
                    {
                        pending.Push(argument);
                    }

                    break;
            }
        }
    }

    /// <summary>
    /// Whether everything a part of the formula reads has been worked out. To work something out before it would
    /// be come to could change what formulas that read one another come to.
    /// </summary>
    public bool IsSettled(FormulaNode node)
    {
        foreach (var area in Areas(node))
        {
            if (!Book.IsSettled(area))
            {
                return false;
            }
        }

        return true;
    }

    // Values

    /// <summary>A cell's value, read through the workbook so its formula is worked out first.</summary>
    public FormulaValue CellValue(int sheetIndex, int rowNumber, int columnNumber) =>
        Book.Value(sheetIndex, rowNumber, columnNumber, this);

    /// <summary>
    /// What a value is where one value or an array is wanted: a single cell's content, or a range read
    /// whole (in array mode) or narrowed to this cell's row or column.
    /// </summary>
    public FormulaValue Operand(FormulaValue value)
    {
        if (value.IsReferences)
        {
            // OFFSET(E1,{1,2},0)*1: the first of them, or in an array formula #VALUE!.
            return ArrayMode ? FormulaValue.FromError(FormulaError.Value) : Scalar(value);
        }

        if (!value.IsReference)
        {
            return value;
        }

        var area = value.Area;
        if (area.IsSingleCell)
        {
            return CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
        }

        if (ArrayMode)
        {
            return FormulaValue.FromArray(Values(area));
        }

        return Intersect(area);
    }

    // The same of a part of the formula, of which an operator takes the first of an array where it is what IF
    // and the like answer with.
    FormulaValue Operand(FormulaNode node) =>
        Operand(node, Evaluate(node));

    /// <summary>The same, of what that part of the formula has come to.</summary>
    public FormulaValue Operand(FormulaNode node, FormulaValue value)
    {
        if (value.IsArray &&
            !ArrayMode &&
            IsPicked(node))
        {
            return Scalar(value);
        }

        return Operand(value);
    }

    /// <summary>One value: a range narrowed to this cell, an array's first.</summary>
    public FormulaValue Scalar(FormulaValue value)
    {
        if (value.IsReferences)
        {
            return Scalar(value.Array[0, 0]);
        }

        if (value.IsReference)
        {
            var area = value.Area;
            if (area.IsSingleCell)
            {
                return CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
            }

            return Intersect(area);
        }

        if (value.IsArray)
        {
            var array = value.Array;
            if (array.Length == 0)
            {
                return FormulaValue.FromError(FormulaError.Value);
            }

            return array[0, 0];
        }

        return value;
    }

    // Implicit intersection: the range's cell in this cell's row, if it is one column, or column.
    FormulaValue Intersect(FormulaArea area)
    {
        if (area.FirstColumn == area.LastColumn &&
            Row >= area.FirstRow &&
            Row <= area.LastRow)
        {
            return CellValue(area.Sheet, Row, area.FirstColumn);
        }

        if (area.FirstRow == area.LastRow &&
            Column >= area.FirstColumn &&
            Column <= area.LastColumn)
        {
            return CellValue(area.Sheet, area.FirstRow, Column);
        }

        return FormulaValue.FromError(FormulaError.Value);
    }

    /// <summary>
    /// A range's values as an array, those of a whole column or row as far as there are any (<see cref="Bounded"/>).
    /// </summary>
    public FormulaValue[,] Values(FormulaArea area)
    {
        var bounded = Bounded(area);
        var values = new FormulaValue[bounded.Rows, bounded.Columns];
        if (bounded.Sheet < 0 ||
            bounded.Sheet >= Book.Sheets.Count)
        {
            return values;
        }

        if (Book.Settle(bounded))
        {
            foreach (var cell in Book.Sheets[bounded.Sheet].In(bounded.FirstRow, bounded.FirstColumn, bounded.LastRow, bounded.LastColumn))
            {
                Volatile |= cell.Volatile;
                values[cell.Row - bounded.FirstRow, cell.Column - bounded.FirstColumn] = cell.Value;
            }

            return values;
        }

        for (var r = 0; r < bounded.Rows; r++)
        {
            for (var c = 0; c < bounded.Columns; c++)
            {
                values[r, c] = CellValue(bounded.Sheet, bounded.FirstRow + r, bounded.FirstColumn + c);
            }
        }

        return values;
    }

    /// <summary>
    /// A range to be worked cell by cell, whole but where that is more cells than there is sense in making: a whole
    /// column goes to the row after the last that any sheet has something in. The blank cells of a range count,
    /// <c>SUMPRODUCT(--(A1:A99=""))</c>, and of two ranges as long as one another as much is left, whatever rows and
    /// sheets they are of.
    /// </summary>
    public FormulaArea Bounded(FormulaArea area)
    {
        var bounded = Cut(area);
        if (bounded.Rows < area.Rows)
        {
            cutRows = (bounded.Rows, area.Rows);
        }

        if (bounded.Columns < area.Columns)
        {
            cutColumns = (bounded.Columns, area.Columns);
        }

        return bounded;
    }

    /// <summary>What <see cref="Bounded"/> leaves of a range, for one that is not to be worked.</summary>
    public FormulaArea Cut(FormulaArea area)
    {
        if ((long) area.Rows * area.Columns <= roomForAll)
        {
            return area;
        }

        return area with
        {
            LastRow = Math.Min(area.LastRow, area.FirstRow + Book.MaxRow),
            LastColumn = Math.Min(area.LastColumn, area.FirstColumn + Book.MaxColumn)
        };
    }

    // How many rows and columns were left of the last range that was cut, and how many it has.
    (int Left, int All)? cutRows;
    (int Left, int All)? cutColumns;

    /// <summary>
    /// How many rows and columns a formula's result has. One made of a whole column has as many as that, and not only
    /// those that were worked out.
    /// </summary>
    public (int Rows, int Columns) Extent(FormulaValue result)
    {
        if (!result.IsArray)
        {
            return (1, 1);
        }

        var rows = result.Array.GetLength(0);
        var columns = result.Array.GetLength(1);
        return (rows == cutRows?.Left ? cutRows.Value.All : rows, columns == cutColumns?.Left ? cutColumns.Value.All : columns);
    }

    // The most cells a range is always taken whole with.
    const int roomForAll = 1 << 17;

    /// <summary>A value as an array: a range read whole, a single value one by one.</summary>
    public FormulaValue[,] ToArray(FormulaValue value)
    {
        if (value.IsReference)
        {
            return Values(value.Area);
        }

        if (value.IsArray ||
            value.IsReferences)
        {
            return value.Array;
        }

        return new[,]
        {
            {
                value
            }
        };
    }

    /// <summary>The cells a range has, with what is in them, for the functions that skip blanks.</summary>
    public IEnumerable<(FormulaCell Cell, FormulaValue Value)> Cells(FormulaArea area)
    {
        if (area.Sheet < 0 ||
            area.Sheet >= Book.Sheets.Count)
        {
            yield break;
        }

        var settled = Book.Settle(area);
        var cells = Book.Sheets[area.Sheet].In(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn);
        if (settled)
        {
            foreach (var cell in cells)
            {
                Volatile |= cell.Volatile;
                yield return (cell, cell.Value);
            }

            yield break;
        }

        // A cell worked out as it is come to can be an array formula that puts cells in the range.
        foreach (var cell in cells.ToList())
        {
            yield return (cell, Book.Value(cell, this));
        }
    }

    /// <summary>What is remembered of a range, null while it is to be read through (<see cref="RangeMemory.Run"/>).</summary>
    public RangeRun? Run(FormulaArea area, RangeFilter filter = RangeFilter.None)
    {
        if (Book.Settle(area))
        {
            return Book.Memory.Run(area, filter);
        }

        return null;
    }

    /// <summary>
    /// The numbers of a range by their size where it starts in a row of its own, which of them are in it, and the
    /// first error that is in it too; null while they are to be put in order for it alone.
    /// </summary>
    public (SizedNumbers Numbers, (int From, int To) Within, FormulaError? Error)? Sized(FormulaArea area)
    {
        if (!Book.Settle(area) ||
            Book.Memory.Sized(area) is not { } numbers)
        {
            return null;
        }

        var tally = new RangeTally();
        Add(area, RangePart.Counts, RangeFilter.None, ref tally);
        return (numbers, numbers.Within(area.FirstRow, area.LastRow), tally.Error);
    }

    /// <summary>Where the values of a range one column wide stand, null while it is to be read through.</summary>
    public ColumnIndex? Index(FormulaArea area)
    {
        if (!Book.Settle(area) ||
            Book.Memory.Index(area) is not { } index)
        {
            return null;
        }

        Volatile |= Book.Sheets[area.Sheet].Column(area.FirstColumn) is {Volatile: true};
        return index;
    }

    /// <summary>
    /// The same of a range some columns wide; null as well for one that is wider than it is high, of which there is
    /// little to know.
    /// </summary>
    public WideIndex? Wide(FormulaArea area)
    {
        if (area.Columns == 1 ||
            area.Rows <= RangeRun.Short ||
            area.Rows < area.Columns)
        {
            return null;
        }

        var sheet = Book.Sheets[area.Sheet];
        var columns = new List<(int, ColumnIndex)>();
        for (var column = area.FirstColumn; column <= Math.Min(area.LastColumn, sheet.MaxColumn); column++)
        {
            if (sheet.Column(column) == null)
            {
                continue;
            }

            if (Index(area with {FirstColumn = column, LastColumn = column}) is not { } index)
            {
                return null;
            }

            columns.Add((column - area.FirstColumn, index));
        }

        return new(area, columns);
    }

    /// <summary>
    /// How many rows of some ranges meet the criteria in each row of others, or the one there is for all, as COUNTIFS
    /// counts them; null while they are to be counted, and where a range is not one column or goes on past the last
    /// row there is, all those being blank.
    /// </summary>
    public RowCounts? Counts(IReadOnlyList<FormulaArea> ranges, IReadOnlyList<ProductOperand> criteria)
    {
        var asked = criteria.Where(_ => _.Area != null).Select(_ => _.Area!.Value).ToList();
        if (!Book.Remembers ||
            asked.Count == 0 ||
            !ranges.All(_ => IsColumnBeside(_, ranges[0])) ||
            !asked.TrueForAll(_ => IsColumnBeside(_, asked[0]) && Tally(_, RangePart.Counts).Error == null))
        {
            return null;
        }

        foreach (var range in ranges)
        {
            Tally(range, RangePart.Counts);
        }

        return Book.Memory.Counts(
            [.. ranges.Select(Whole)],
            [.. criteria.Select(_ => _.Area is { } area ? ProductOperand.Of(Whole(area)) : _)]);
    }

    /// <summary>Whether a comparison with one value holds in each row of a range, as a number, on the same terms.</summary>
    public ReadOnlyMemory<double>? Compared(string op, FormulaArea area, FormulaValue single)
    {
        if (!Book.Remembers ||
            !IsColumnBeside(area, area) ||
            Book.Memory.Compared(op, Whole(area), single) is not { } held)
        {
            return null;
        }

        return held.AsMemory(area.FirstRow - 1, area.Rows);
    }

    /// <summary>
    /// Where MATCH finds each value of one column in another, counted from the range's first row, on the same terms: 0
    /// or a place past the range for nowhere, and less for a value that is not looked for so.
    /// </summary>
    public ReadOnlyMemory<double>? Placed(FormulaArea values, FormulaArea range)
    {
        if (!Book.Remembers ||
            !IsColumnBeside(values, values) ||
            !IsColumnBeside(range, range) ||
            Book.Memory.Placed(Whole(values), Whole(range) with {FirstRow = range.FirstRow}) is not { } found)
        {
            return null;
        }

        Tally(values, RangePart.Counts);
        Tally(range, RangePart.Counts);
        return found.AsMemory(values.FirstRow - 1, values.Rows);
    }

    // Whether an area is one column of the same rows as another, in a column that has been worked out.
    bool IsColumnBeside(FormulaArea area, FormulaArea other) =>
        area.Columns == 1 &&
        area.FirstRow == other.FirstRow &&
        area.LastRow == other.LastRow &&
        IsWhollySettled(area);

    bool IsWhollySettled(FormulaArea area) =>
        area.Sheet >= 0 &&
        area.Sheet < Book.Sheets.Count &&
        area.LastRow <= Book.Sheets[area.Sheet].MaxRow &&
        Book.IsSettled(Whole(area));

    // An area with every row its sheet has.
    FormulaArea Whole(FormulaArea area) =>
        area with {FirstRow = 1, LastRow = Book.Sheets[area.Sheet].MaxRow};

    /// <summary>Which rows of a range's columns are the same, on the same terms.</summary>
    public DistinctRows? Distinct(FormulaArea area)
    {
        if (!Book.Remembers ||
            !IsWhollySettled(area))
        {
            return null;
        }

        Tally(area, RangePart.Counts);
        var all = Whole(area);
        return Book.Memory.Distinct(all, () => ToArray(FormulaValue.FromArea(all)));
    }

    /// <summary>
    /// The numbers of one column by their size, for a range that starts wherever it does, and which of them are in it;
    /// null on the same terms.
    /// </summary>
    public (SizedNumbers Numbers, (int From, int To) Within)? SizedBeside(FormulaArea area) =>
        Book.Remembers &&
        area.Columns == 1 &&
        IsWhollySettled(area) &&
        Tally(area, RangePart.Counts).Error == null &&
        Book.Memory.SizedBeside(area) is { } numbers
            ? (numbers, numbers.Within(area.FirstRow, area.LastRow))
            : null;

    /// <summary>What a range comes to, as far as a part of it is wanted.</summary>
    public RangeTally Tally(FormulaArea area, RangePart part, RangeFilter filter = RangeFilter.None)
    {
        if (Run(area, filter) is { } run)
        {
            return Tally(run, area.LastRow);
        }

        var tally = new RangeTally();
        Add(area, part, filter, ref tally);
        return tally;
    }

    public RangeTally Tally(RangeRun run, int lastRow)
    {
        var tally = run.Tally(lastRow);
        Volatile |= tally.Volatile;
        return tally;
    }

    /// <summary>Puts a range's numbers in a list, in the order they are read, or gives the first error there is.</summary>
    public FormulaError? Numbers(FormulaArea area, RangeFilter filter, List<double> into)
    {
        foreach (var (cell, value) in Cells(area))
        {
            if (Book.Sheets[area.Sheet].LeavesOut(cell, filter))
            {
                continue;
            }

            if (value.IsError)
            {
                return value.Error;
            }

            if (value.IsNumber)
            {
                into.Add(value.Number);
            }
        }

        return null;
    }

    /// <summary>Goes on with a tally through a range, as far as a part of it is wanted.</summary>
    public void Add(FormulaArea area, RangePart part, RangeFilter filter, ref RangeTally tally)
    {
        if (area.Sheet < 0 ||
            area.Sheet >= Book.Sheets.Count)
        {
            return;
        }

        var cells = Book.Sheets[area.Sheet];
        if (!Book.Settle(area))
        {
            foreach (var (cell, value) in Cells(area))
            {
                if (!cells.LeavesOut(cell, filter))
                {
                    tally.Add(value);
                }
            }

            return;
        }

        if (part != RangePart.Product &&
            Book.Memory.Stretches(area, filter) is { } stretches)
        {
            var before = stretches.Work;
            stretches.Add(area.FirstRow, Math.Min(area.LastRow, cells.MaxRow) + 1, part, ref tally);
            WentThrough(stretches.Work - before);
            Volatile |= tally.Volatile;
            return;
        }

        foreach (var cell in cells.In(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn))
        {
            if (!cells.LeavesOut(cell, filter))
            {
                tally.Add(cell);
            }
        }

        Volatile |= tally.Volatile;
    }

    // Operators

    FormulaValue Unary(UnaryNode node)
    {
        switch (node.Operator)
        {
            case "@":
                return Scalar(Evaluate(node.Operand));
            case "+":
                var same = Evaluate(node.Operand);
                return same.IsReferences ? same : Operand(node.Operand, same);
            default:
                return Map(Operand(node.Operand), _ =>
                {
                    var number = FormulaCoercion.ToNumber(_, Book.DateReading);
                    if (number.IsError)
                    {
                        return number;
                    }

                    return FormulaValue.FromNumber(-number.Number);
                });
        }
    }

    FormulaValue Binary(BinaryNode node)
    {
        if (node.Operator == ":")
        {
            return Span(Evaluate(node.Left), Evaluate(node.Right));
        }

        var leftValue = Operand(node.Left);
        var rightValue = Operand(node.Right);
        if (leftValue.IsArray ||
            rightValue.IsArray)
        {
            return Pairwise(leftValue, rightValue, (l, r) => Scalar(node.Operator, l, r));
        }

        return Scalar(node.Operator, leftValue, rightValue);
    }

    // A1:INDEX(...) — the rectangle that holds both references.
    static FormulaValue Span(FormulaValue left, FormulaValue right)
    {
        if (left.IsError)
        {
            return left;
        }

        if (right.IsError)
        {
            return right;
        }

        if (!left.IsReference ||
            !right.IsReference ||
            left.Area.Sheet != right.Area.Sheet)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        var a = left.Area;
        var b = right.Area;
        return FormulaValue.FromArea(new(
            a.Sheet,
            Math.Min(a.FirstRow, b.FirstRow),
            Math.Min(a.FirstColumn, b.FirstColumn),
            Math.Max(a.LastRow, b.LastRow),
            Math.Max(a.LastColumn, b.LastColumn)));
    }

    /// <summary>An operator between two single values.</summary>
    public FormulaValue Scalar(string op, FormulaValue left, FormulaValue right)
    {
        // A function is nothing to be worked with or compared.
        if (left.Lambda != null ||
            right.Lambda != null)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        switch (op)
        {
            case "&":
                var leftText = FormulaCoercion.ToText(left);
                if (leftText.IsError)
                {
                    return leftText;
                }

                var rightText = FormulaCoercion.ToText(right);
                if (rightText.IsError)
                {
                    return rightText;
                }

                return FormulaValue.FromText(FormulaCoercion.Join(leftText.Text, rightText.Text));
            case "=" or "<>" or "<" or ">" or "<=" or ">=":
                if (left.IsError)
                {
                    return left;
                }

                if (right.IsError)
                {
                    return right;
                }

                var order = FormulaCoercion.Compare(left, right);
                return FormulaValue.FromBoolean(op switch
                {
                    "=" => order == 0,
                    "<>" => order != 0,
                    "<" => order < 0,
                    ">" => order > 0,
                    "<=" => order <= 0,
                    _ => order >= 0
                });
            default:
                return Arithmetic(left, right, op);
        }
    }

    FormulaValue Arithmetic(FormulaValue left, FormulaValue right, string op)
    {
        var a = FormulaCoercion.ToNumber(left, Book.DateReading);
        if (a.IsError)
        {
            return a;
        }

        var b = FormulaCoercion.ToNumber(right, Book.DateReading);
        if (b.IsError)
        {
            return b;
        }

        var x = a.Number;
        var y = b.Number;
        switch (op)
        {
            case "+":
                return FormulaValue.FromNumber(x + y);
            case "-":
                return FormulaValue.FromNumber(x - y);
            case "*":
                return FormulaValue.FromNumber(x * y);
            case "/":
                if (y == 0)
                {
                    return FormulaValue.FromError(FormulaError.DivideByZero);
                }

                return FormulaValue.FromNumber(x / y);
            case "^":
                return FormulaPower.Raise(x, y);
            default:
                return FormulaValue.FromError(FormulaError.Value);
        }
    }

    /// <summary>A function applied to each value of an array, or to the one value.</summary>
    public static FormulaValue Map(FormulaValue value, Func<FormulaValue, FormulaValue> map)
    {
        if (!value.IsArray)
        {
            return map(value);
        }

        var source = value.Array;
        var result = new FormulaValue[source.GetLength(0), source.GetLength(1)];
        for (var r = 0; r < source.GetLength(0); r++)
        {
            for (var c = 0; c < source.GetLength(1); c++)
            {
                result[r, c] = map(source[r, c]);
            }
        }

        return FormulaValue.FromArray(result);
    }

    /// <summary>
    /// Two arrays combined value by value. A single value, a single row or a single column is
    /// stretched to the other's size, as Excel stretches it; past the smaller array's end is #N/A.
    /// </summary>
    public static FormulaValue Pairwise(FormulaValue left, FormulaValue right, Func<FormulaValue, FormulaValue, FormulaValue> combine)
    {
        var a = left.IsArray
            ? left.Array
            : new[,]
            {
                {
                    left
                }
            };
        var b = right.IsArray
            ? right.Array
            : new[,]
            {
                {
                    right
                }
            };
        var rows = Math.Max(a.GetLength(0), b.GetLength(0));
        var columns = Math.Max(a.GetLength(1), b.GetLength(1));
        var result = new FormulaValue[rows, columns];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                if (At(a, r, c) is not { } x ||
                    At(b, r, c) is not { } y)
                {
                    result[r, c] = FormulaValue.FromError(FormulaError.NotAvailable);
                    continue;
                }

                result[r, c] = combine(x, y);
            }
        }

        return FormulaValue.FromArray(result);
    }

    static FormulaValue? At(FormulaValue[,] values, int r, int c)
    {
        var rows = values.GetLength(0);
        var columns = values.GetLength(1);
        if (rows == 1)
        {
            r = 0;
        }

        if (columns == 1)
        {
            c = 0;
        }

        if (r >= rows ||
            c >= columns)
        {
            return null;
        }

        return values[r, c];
    }
}
