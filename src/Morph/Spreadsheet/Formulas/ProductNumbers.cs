using System.Buffers;

/// <summary>
/// Works a SUMPRODUCT out in plain numbers, in arrays used again and again. The usual one,
/// <c>SUMPRODUCT((A1:A9=A1)*(B1:B9&gt;5)*C1:C9)</c>, is numbers and comparisons throughout, and making a
/// <see cref="FormulaValue"/> of each cell at each step took gigabytes over a few thousand rows of them.
///
/// It gives up, with null, on anything that has more to it than that: an error, text to be worked with, a
/// result too large, ranges of which one does not stretch to the other. The formula is then worked out value by
/// value, which knows what Excel makes of each. It gives up as well where something it reads is still to be worked out, which is
/// so in formulas that read one another in a circle: which of them comes first shows in what they come to, and
/// the ranges are not read here in the order they would be.
/// </summary>
sealed class ProductNumbers(FormulaEvaluator evaluator) :
    IDisposable
{
    readonly List<double[]> rented = [];

    // What the parts that are not operations have been found to be, so that a formula looked at in more than
    // one way works none of them out twice; and while its terms are worked out, a 1 for each condition.
    readonly Dictionary<FormulaNode, ProductOperand?> worked = new(ReferenceEqualityComparer.Instance);

    // The most numbers a row or a column is stretched to: one of either as long as a sheet's are would be many more
    // than there is room for.
    const int room = 1 << 24;

    public double? Sum(FunctionArguments args)
    {
        if (!IsSettled(args))
        {
            return null;
        }

        new HeadedColumns(evaluator, this, args).Pick();
        if (new OrderedProduct(evaluator, this, args).Sum() is { } ordered)
        {
            return ordered;
        }

        if (Product(args, false) is not { } product)
        {
            return null;
        }

        var total = 0d;
        foreach (var number in product.Numbers.Span)
        {
            total += number;
        }

        return total;
    }

    /// <summary>
    /// What a function other than SUMPRODUCT makes of its one argument in an array formula,
    /// <c>{=SUM((A2:A9=A2)*C2:C9)}</c>, or null on the same terms.
    /// </summary>
    public RangeTally? Tally(FunctionArguments args)
    {
        if (!IsSettled(args))
        {
            return null;
        }

        var headed = new HeadedColumns(evaluator, this, args);
        headed.Pick();
        if (new OrderedProduct(evaluator, this, args).Tally() is { } held)
        {
            held.AddZeros(headed.LeftOut, headed.IsLastLeftOut);
            return held;
        }

        if (Product(args, false) is not { } product)
        {
            return null;
        }

        var tally = new RangeTally();
        foreach (var number in product.Numbers.Span)
        {
            tally.Add(number);
        }

        tally.AddZeros(headed.LeftOut, headed.IsLastLeftOut);
        return tally;
    }

    /// <summary>Takes a part of the formula for something else that comes to the same.</summary>
    public void Pick(FormulaNode node, ProductOperand operand) =>
        worked[node] = operand;

    /// <summary>The one value a comparison has been taken for, or null.</summary>
    public ProductOperand? Picked(FormulaNode node) =>
        node is BinaryNode binary &&
        ProductCondition.TestOf(binary.Operator) != null
            ? worked.GetValueOrDefault(node)
            : null;

    bool IsSettled(FunctionArguments args)
    {
        for (var index = 0; index < args.Count; index++)
        {
            if (!evaluator.IsSettled(args.Node(index)))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>Hands the arrays back.</summary>
    public void Dispose()
    {
        foreach (var array in rented)
        {
            ArrayPool<double>.Shared.Return(array);
        }

        rented.Clear();
    }

    /// <summary>
    /// What the arguments multiplied come to for each cell with a 1 for some parts of them, or one number where
    /// that is the same for all; null when they cannot be worked out in numbers, or are of another size. The
    /// parts are comparisons, which leaves what there is where they hold, and a value the rest is multiplied by.
    /// Every range is taken so many rows further down than it is written, and the size is that of one of them, of
    /// which each cell has as many numbers as a table beside it has columns.
    /// </summary>
    public ProductTerms? Terms(FunctionArguments args, IReadOnlyList<FormulaNode> ones, FormulaArea size, int further)
    {
        var written = worked.ToList();
        foreach (var (node, operand) in written)
        {
            if (operand is {Area: { } range})
            {
                worked[node] = ProductOperand.Of(Further(range, further));
            }
        }

        foreach (var one in ones)
        {
            worked[one] = ProductOperand.Of(FormulaValue.FromNumber(1));
        }

        var isVolatile = evaluator.Volatile;
        try
        {
            var area = Further(size, further);
            if (Product(args, true) is not { } product ||
                (!product.IsSingle && !IsOf(product, area) && !(args.Count == 1 && area.Columns == 1 && product.Rows == area.Rows)))
            {
                return null;
            }

            return Numbers(product) is { } numbers
                ? new(numbers.ToArray(), product.IsSingle ? 1 : product.Columns / area.Columns)
                : null;
        }
        finally
        {
            foreach (var one in ones)
            {
                worked.Remove(one);
            }

            foreach (var (node, operand) in written)
            {
                worked[node] = operand;
            }

            // What rests on TODAY and the like further down than the formula reads does not make it do so.
            evaluator.Volatile = isVolatile;
        }
    }

    static bool IsOf(ProductOperand operand, FormulaArea area) =>
        operand.Rows == area.Rows &&
        operand.Columns == area.Columns;

    /// <summary>
    /// A range so many rows further down. One row that is beside others that have more, as the headings of a table
    /// are, stays what it is.
    /// </summary>
    public static FormulaArea Further(FormulaArea area, int rows) =>
        area.Rows == 1 ? area : area with {LastRow = area.LastRow + rows};

    // The arguments multiplied together, which are all of one size. One that is a single value is not, unless it is
    // only for having a 1 in the place of its conditions.
    ProductOperand? Product(FunctionArguments args, bool held)
    {
        var product = default(ProductOperand?);
        for (var index = 0; index < args.Count; index++)
        {
            if (Argument(args, index) is not { } argument ||
                (argument.IsSingle && !held) ||
                Factors(argument) is not { } factors)
            {
                return null;
            }

            if (product is not { } before)
            {
                product = factors;
                continue;
            }

            if (!before.IsSingle &&
                !factors.IsSingle &&
                (before.Rows != factors.Rows || before.Columns != factors.Columns))
            {
                return null;
            }

            product = Combine("*", before, factors);
            if (product == null)
            {
                return null;
            }
        }

        return product;
    }

    /// <summary>What an argument is. Anything but an operation is worked out as an argument is, once.</summary>
    public ProductOperand? Argument(FunctionArguments args, int index)
    {
        var node = args.Node(index);
        if (IsOperation(node))
        {
            return Work(node);
        }

        if (!worked.TryGetValue(node, out var operand))
        {
            operand = Derived(node) ?? Operand(args.Raw(index));
            worked[node] = operand;
        }

        return operand;
    }

    public static bool IsOperation(FormulaNode node) =>
        node is UnaryNode or PercentNode or BinaryNode;

    Memory<double> Rent(int count)
    {
        var array = ArrayPool<double>.Shared.Rent(count);
        evaluator.WentThrough(count);
        rented.Add(array);
        return array.AsMemory(0, count);
    }

    // What SUMPRODUCT multiplies by: a number as it is, and anything else in a cell 0.
    ProductOperand? Factors(ProductOperand operand)
    {
        if (operand.Logical)
        {
            return null;
        }

        if (operand.Area is not { } area)
        {
            return operand;
        }

        if (evaluator.Tally(area, RangePart.Counts).Error != null)
        {
            return null;
        }

        return operand.With(Read(area));
    }

    /// <summary>What a part of the formula is; null where it is more than numbers.</summary>
    public ProductOperand? Work(FormulaNode node)
    {
        if (worked.TryGetValue(node, out var known))
        {
            return known;
        }

        switch (node)
        {
            case UnaryNode {Operator: "+"} plus:
                return Work(plus.Operand);
            case UnaryNode {Operator: "-"} minus:
                return Combine("*", Work(minus.Operand), ProductOperand.Of(FormulaValue.FromNumber(-1)));
            case PercentNode percent:
                return Combine("/", Work(percent.Operand), ProductOperand.Of(FormulaValue.FromNumber(100)));
            case BinaryNode {Operator: not (":" or "&")} binary:
                if (Work(binary.Left) is not { } left)
                {
                    return null;
                }

                return Combine(binary.Operator, left, Work(binary.Right));
            default:
                var operand = Derived(node) ?? Operand(evaluator.Evaluate(node));
                worked[node] = operand;
                return operand;
        }
    }

    // What a function makes of a column, or texts joined, as cells of their own.
    ProductOperand? Derived(FormulaNode node) =>
        node is CallNode or BinaryNode {Operator: "&"} &&
        evaluator.Derived(node) is { } area
            ? ProductOperand.Of(area)
            : null;

    ProductOperand? Operand(FormulaValue value)
    {
        if (value.IsReference)
        {
            // As far as the sheet has cells, which is as far as the values would be read.
            var area = evaluator.Bounded(value.Area);
            if (area.Sheet < 0 ||
                area.Sheet >= evaluator.Book.Sheets.Count)
            {
                return null;
            }

            if (area.IsSingleCell)
            {
                return ProductOperand.Of(evaluator.CellValue(area.Sheet, area.FirstRow, area.FirstColumn));
            }

            if (!evaluator.Book.Settle(area))
            {
                return null;
            }

            return ProductOperand.Of(area);
        }

        if (!value.IsArray)
        {
            return ProductOperand.Of(value);
        }

        var array = value.Array;
        var kind = array.Length == 0 ? FormulaValueKind.Blank : array[0, 0].Kind;
        if (kind is not (FormulaValueKind.Number or FormulaValueKind.Boolean))
        {
            return null;
        }

        var numbers = Rent(array.Length);
        var place = 0;
        foreach (var each in array)
        {
            if (each.Kind != kind)
            {
                return null;
            }

            numbers.Span[place] = each.Number;
            place++;
        }

        return new(default, null, numbers, kind == FormulaValueKind.Boolean, array.GetLength(0), array.GetLength(1));
    }

    ProductOperand? Combine(string op, ProductOperand? left, ProductOperand? right)
    {
        if (left is not { } first ||
            right is not { } second)
        {
            return null;
        }

        if (first.IsSingle &&
            second.IsSingle)
        {
            return ProductOperand.Of(evaluator.Scalar(op, first.Single, second.Single));
        }

        // One row beside a column, or beside cells with as many columns, is there in each of the rows, and one
        // column in each of the columns.
        if (!first.IsSingle &&
            !second.IsSingle &&
            !(IsAlong(first.Rows, second.Rows) && IsAlong(first.Columns, second.Columns)))
        {
            return null;
        }

        var size = new ProductOperand(default, null, default, false, Math.Max(first.Rows, second.Rows), Math.Max(first.Columns, second.Columns));
        var count = (long) size.Rows * size.Columns;
        if (count > room &&
            count > Math.Max(first.Count, second.Count))
        {
            return null;
        }

        return op switch
        {
            "+" or "-" or "*" or "/" or "^" => Arithmetic(op, first, second, size),
            _ => Comparison(op, first, second, size)
        };
    }

    static bool IsAlong(int first, int second) =>
        first == second ||
        first == 1 ||
        second == 1;

    ProductOperand? Arithmetic(string op, ProductOperand left, ProductOperand right, ProductOperand size)
    {
        if (Numbers(left) is not { } first ||
            Numbers(right) is not { } second)
        {
            return null;
        }

        var result = Rent(size.Count);
        var isFinite = true;
        for (var row = 0; Stretched(left, first, right, second, size, result, ref row) is var (one, beside, into); row++)
        {
            isFinite &= NumberArrays.Work(op, one.Span, beside.Span, into.Span);
        }

        return isFinite ? size.With(result) : null;
    }

    // What is worked out together in a row: all there is in the first where neither has to be stretched, or either is
    // one number, and otherwise what each has for that row. Null past the last.
    static (ReadOnlyMemory<double> One, ReadOnlyMemory<double> Beside, Memory<double> Into)? Stretched(
        ProductOperand left,
        ReadOnlyMemory<double> first,
        ProductOperand right,
        ReadOnlyMemory<double> second,
        ProductOperand size,
        Memory<double> result,
        ref int row)
    {
        if (row >= size.Rows)
        {
            return null;
        }

        if ((first.Length == 1 || first.Length == size.Count) &&
            (second.Length == 1 || second.Length == size.Count))
        {
            row = size.Rows;
            return (first, second, result);
        }

        return (Row(left, first, row), Row(right, second, row), result.Slice(row * size.Columns, size.Columns));
    }

    static ReadOnlyMemory<double> Row(ProductOperand operand, ReadOnlyMemory<double> numbers, int row) =>
        numbers.Length == 1 || operand.Rows == 1 ? numbers : numbers.Slice(row * operand.Columns, operand.Columns);

    // An operand as numbers, one for a single value; null when some of it is not one.
    ReadOnlyMemory<double>? Numbers(ProductOperand operand)
    {
        if (operand.IsSingle)
        {
            var number = FormulaCoercion.ToNumber(operand.Single, evaluator.Book.DateSystem);
            if (number.IsError)
            {
                return null;
            }

            return new double[] {number.Number};
        }

        if (operand.Area is not { } area)
        {
            return operand.Numbers;
        }

        if (IsPlain(area))
        {
            return Read(area);
        }

        var numbers = Rent(operand.Count);
        numbers.Span.Clear();
        foreach (var cell in Cells(area))
        {
            var number = FormulaCoercion.ToNumber(cell.Value, evaluator.Book.DateSystem);
            if (number.IsError)
            {
                return null;
            }

            numbers.Span[Place(area, cell)] = number.Number;
        }

        return numbers;
    }

    // Whether there is nothing in some cells but numbers.
    bool IsPlain(FormulaArea area)
    {
        var tally = evaluator.Tally(area, RangePart.Counts);
        return tally.Numbers == tally.Filled;
    }

    // The numbers of some cells, 0 for a cell with none.
    ReadOnlyMemory<double> Read(FormulaArea area)
    {
        if (evaluator.Book.Memory.Numbers(area) is { } known)
        {
            return known;
        }

        var numbers = Rent(area.Rows * area.Columns);
        numbers.Span.Clear();
        foreach (var cell in Cells(area))
        {
            if (cell.Value.IsNumber)
            {
                numbers.Span[Place(area, cell)] = cell.Value.Number;
            }
        }

        return numbers;
    }

    AreaCells Cells(FormulaArea area) =>
        evaluator.Book.Sheets[area.Sheet].In(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn);

    static int Place(FormulaArea area, FormulaCell cell) =>
        (cell.Row - area.FirstRow) * area.Columns + cell.Column - area.FirstColumn;

    ProductOperand? Comparison(string op, ProductOperand left, ProductOperand right, ProductOperand size)
    {
        if (left.IsSingle)
        {
            return Comparison(
                op switch
                {
                    "<" => ">",
                    ">" => "<",
                    "<=" => ">=",
                    ">=" => "<=",
                    _ => op
                },
                right,
                left,
                size);
        }

        if (left.Logical ||
            right.Logical)
        {
            return null;
        }

        if (left.Area is { } area &&
            !IsPlain(area))
        {
            return right.IsSingle ? Comparison(op, left, area, right.Single) : null;
        }

        if (right.Area is { } other &&
            !IsPlain(other))
        {
            return null;
        }

        // A blank cell beside a number is 0, and so it is read.
        if (right is
            {
                IsSingle: true,
                Single.Kind: not (FormulaValueKind.Number or FormulaValueKind.Blank)
            })
        {
            return null;
        }

        if (Numbers(left) is not { } first ||
            Numbers(right) is not { } second)
        {
            return null;
        }

        var result = Rent(size.Count);
        for (var row = 0; Stretched(left, first, right, second, size, result, ref row) is var (one, beside, into); row++)
        {
            NumberArrays.Compare(op, one.Span, beside.Span, into.Span);
        }

        return size.With(result, true);
    }

    // Cells of any kind compared with one value.
    ProductOperand? Comparison(string op, ProductOperand operand, FormulaArea area, FormulaValue single)
    {
        if (single.IsError ||
            evaluator.Tally(area, RangePart.Counts).Error != null)
        {
            return null;
        }

        var result = Rent(operand.Count);
        var numbers = result.Span;
        var ofBlank = NumberArrays.Holds(op, FormulaCoercion.Compare(FormulaValue.Blank, single));
        numbers.Fill(ofBlank);

        // The cells that are the same as a text or a number are few, and an index knows them.
        if (op is "=" or "<>" &&
            ofBlank == NumberArrays.Holds(op, 1) &&
            single.IsNumber | single.IsText &&
            evaluator.Index(area) is { } index)
        {
            var rows = single.IsNumber
                ? index.Rounded(single.Number, area.FirstRow, area.LastRow)
                : index.Words(single.Text, area.FirstRow, area.LastRow);
            foreach (var row in rows)
            {
                numbers[row - area.FirstRow] = NumberArrays.Holds(op, 0);
            }

            return operand.With(result, true);
        }

        foreach (var cell in Cells(area))
        {
            numbers[Place(area, cell)] = NumberArrays.Holds(op, FormulaCoercion.Compare(cell.Value, single));
        }

        return operand.With(result, true);
    }
}
