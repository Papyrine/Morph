using System.Buffers;
using System.Runtime.InteropServices;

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

    /// <summary>What a SUMPRODUCT comes to.</summary>
    public FormulaValue? Sum(FunctionArguments args)
    {
        if (!IsSettled(args))
        {
            return null;
        }

        new HeadedColumns(evaluator, this, args).Pick();
        if (new OrderedProduct(evaluator, this, args).Sum() is { } ordered)
        {
            return FormulaValue.FromNumber(ordered);
        }

        if (Product(args, false) is not { } product)
        {
            return null;
        }

        if (product.Error is { } error)
        {
            return FormulaValue.FromError(error);
        }

        var total = 0d;
        foreach (var number in product.Numbers.Span)
        {
            total += number;
        }

        return FormulaValue.FromNumber(total);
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
        Add(product.Numbers.Span, product.Error, ref tally);
        tally.AddZeros(headed.LeftOut, headed.IsLastLeftOut);
        return tally;
    }

    static void Add(ReadOnlySpan<double> numbers, FormulaError? error, ref RangeTally tally)
    {
        foreach (var number in numbers)
        {
            if (error is { } failure &&
                double.IsNaN(number))
            {
                tally.Fail(failure);
                continue;
            }

            tally.Add(number);
        }
    }

    /// <summary>The same of what an IF picks (<see cref="TryPick"/>).</summary>
    public RangeTally? TallyPicked(FormulaNode node)
    {
        var picked = evaluator.Book.Memory.Rent();
        try
        {
            if (!TryPick(node, picked, out var error))
            {
                return null;
            }

            var tally = new RangeTally();
            Add(CollectionsMarshal.AsSpan(picked), error, ref tally);
            return tally;
        }
        finally
        {
            evaluator.Book.Memory.Return(picked);
        }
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
            if (Product(args, true) is not {Error: null} product ||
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
            operand = Derived(node) ?? Called(node) ?? Operand(args.Raw(index));
            worked[node] = operand;
        }

        return operand;
    }

    public static bool IsOperation(FormulaNode node) =>
        node is UnaryNode or PercentNode or BinaryNode;

    /// <summary>
    /// Whether it is what a function makes of a number or two and nothing else, <c>ABS(A2:A9-A2)</c>, where it does so
    /// of each there is.
    /// </summary>
    public static bool IsOfNumbers(FormulaEvaluator evaluator, FormulaNode node) =>
        evaluator.Work == ArrayWork.All &&
        node is CallNode call &&
        FormulaFunctions.TryGet(call.Name, out var function) &&
        function.IsOfNumbers(call.Arguments);

    /// <summary>
    /// Whether something is worked out cell by cell in an ordinary formula as well, there being no range in it but
    /// those of a FREQUENCY, which answers with an array: <c>SUM(IF(FREQUENCY(A2:A9,A2:A9)&gt;0,1))</c>.
    /// </summary>
    public static bool IsOfFrequencies(FormulaNode node) =>
        node is CallNode {Name: "IF", Arguments.Count: > 1} call
            ? IsFrequencies(call.Arguments[0]) &&
              call.Arguments.Skip(1).All(_ => _ is NumberNode or TextNode or BooleanNode)
            : IsFrequencies(node);

    static bool IsFrequencies(FormulaNode node) =>
        node switch
        {
            CallNode {Name: "FREQUENCY"} => true,
            UnaryNode {Operator: not "@"} unary => IsFrequencies(unary.Operand),
            BinaryNode {Operator: not (":" or "&")} binary =>
                (binary.Left is NumberNode && IsFrequencies(binary.Right)) ||
                (binary.Right is NumberNode && IsFrequencies(binary.Left)),
            _ => false
        };

    /// <summary>
    /// Puts the numbers an IF picks from some by others in a list, <c>{=SUM(IF(ABS(A2:A9-A2)&lt;5,C2:C9))}</c>, from the
    /// first place to the last, no number standing for the one error there may be among them. In the other places there
    /// is something that no function takes for a number, which is left out, or a 0. False where it is some other IF, or
    /// more than numbers.
    /// </summary>
    public bool TryPick(FormulaNode node, List<double> into, out FormulaError? error)
    {
        error = null;
        if (node is not CallNode {Name: "IF"} ||
            !evaluator.IsSettled(node))
        {
            return false;
        }

        bool? zeros = null;
        var held = default(ProductOperand);
        while (node is CallNode {Name: "IF", Arguments: {Count: 2 or 3} arguments})
        {
            bool? isZero = arguments.Count == 2
                ? false
                : arguments[2] switch
                {
                    BooleanNode or TextNode => false,
                    NumberNode {Value: 0} => true,
                    _ => null
                };
            if (isZero == null ||
                (zeros != null && zeros != isZero) ||
                Work(arguments[0]) is not {IsSingle: false, Error: null} test ||
                Numbers(test) is not { } numbers ||
                (!held.IsSingle && !IsAsLarge(held, test)))
            {
                return false;
            }

            zeros = isZero;
            held = held.IsSingle ? test.With(numbers) : test.With(Both(held.Numbers.Span, numbers.Span));
            node = arguments[1];
        }

        if (Values(node, held) is not { } values)
        {
            return false;
        }

        var holds = held.Numbers.Span;
        var picked = values.Numbers.Span;

        // Past the last row of what is picked from there is nothing but #N/A.
        if (picked.Length > 1 &&
            holds[picked.Length..].ContainsAnyExcept(0))
        {
            return false;
        }

        for (var index = 0; index < holds.Length; index++)
        {
            if (holds[index] != 0)
            {
                var number = picked[picked.Length == 1 ? 0 : index];
                into.Add(number);
                if (double.IsNaN(number))
                {
                    error = values.Error;
                }
            }
            else if (zeros == true)
            {
                into.Add(0);
            }
        }

        return true;
    }

    // What is picked: one number, or as many as there are places. A blank cell or a text is more than that.
    // FREQUENCY has a row more than the range that is picked from by it.
    ProductOperand? Values(FormulaNode node, ProductOperand places) =>
        Work(node) is { } values &&
        (values.IsSingle
            ? values.Single.IsNumber
            : (IsAsLarge(values, places) || (values.Columns == 1 && places.Columns == 1 && values.Rows == places.Rows - 1 && values.Rows > 1)) &&
              IsOfNumbers(values)) &&
        Numbers(values) is { } numbers
            ? values.With(numbers) with {Error = values.Error}
            : null;

    // Whether there is a number in each place, or an error that stands for one.
    bool IsOfNumbers(ProductOperand operand) =>
        !operand.Logical &&
        (operand.Area is not { } area || evaluator.Tally(area, RangePart.Counts).Numbers == operand.Count);

    static bool IsAsLarge(ProductOperand operand, ProductOperand other) =>
        operand.Rows == other.Rows &&
        operand.Columns == other.Columns;

    // 1 where neither of two is 0.
    Memory<double> Both(ReadOnlySpan<double> first, ReadOnlySpan<double> second)
    {
        var both = Rent(first.Length);
        for (var index = 0; index < first.Length; index++)
        {
            both.Span[index] = first[index] != 0 && second[index] != 0 ? 1 : 0;
        }

        return both;
    }

    /// <summary>
    /// The numbers that operators make of ranges in an array formula, <c>{=LARGE((A2:A9=A2)*C2:C9,2)}</c>, or null
    /// where that is something else or cannot be worked out in numbers.
    /// </summary>
    public ProductOperand? Array(FormulaNode node)
    {
        if (node is not (UnaryNode {Operator: not "@"} or PercentNode or BinaryNode {Operator: not (":" or "&")}) &&
            !IsOfNumbers(evaluator, node))
        {
            return null;
        }

        return evaluator.IsSettled(node) &&
               Work(node) is {IsSingle: false, Logical: false, Error: null} operand &&
               Numbers(operand) is { } numbers
            ? operand.With(numbers)
            : null;
    }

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
                var operand = Derived(node) ?? Called(node) ?? Operand(evaluator.Evaluate(node));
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

    // What a function makes of numbers, ABS(A2:A9-A2), or the cells it holds for, EXACT(A2:A9,A2), without a value for
    // each. Null where it is some other function, or what it makes of one number is none.
    ProductOperand? Called(FormulaNode node)
    {
        if (node is not CallNode call ||
            evaluator.Work != ArrayWork.All)
        {
            return null;
        }

        if (call.Name is "COUNTIF" or "COUNTIFS")
        {
            return Counted(call);
        }

        if (call is {Name: "FREQUENCY", Arguments: [var data, var limits]})
        {
            return Frequencies(data, limits);
        }

        if (IsOfNumbers(evaluator, node) &&
            FormulaFunctions.TryGet(call.Name, out var function))
        {
            return function.OfNumber is { } ofNumber
                ? OfNumber(ofNumber, call.Arguments[0])
                : OfNumbers(function.OfNumbers!, call.Arguments[0], call.Arguments[1]);
        }

        return call switch
        {
            {Name: "MATCH", Arguments: [var wanted, var range, NumberNode {Value: 0}]} => Placed(wanted, range),
            {Name: "NOT", Arguments: [var turned]} => Turned(Work(turned)),
            {Name: "ISERROR" or "ISERR", Arguments: [CallNode {Name: "SEARCH" or "FIND"} found]} =>
                Turned(Held(new CallNode("ISNUMBER", [found]))),
            _ => Held(call)
        };
    }

    // What something does not hold for.
    ProductOperand? Turned(ProductOperand? held)
    {
        if (held is not {IsSingle: false, Logical: true} operand)
        {
            return null;
        }

        var result = Rent(operand.Count);
        NumberArrays.Work("-", [1], operand.Numbers.Span, result.Span);
        return operand.With(result, true);
    }

    // What a function makes of each number.
    ProductOperand? OfNumber(Func<double, double> map, FormulaNode node)
    {
        if (Work(node) is not {IsSingle: false, Error: null} operand ||
            Numbers(operand) is not { } numbers)
        {
            return null;
        }

        var result = Rent(operand.Count);
        return NumberArrays.Work(map, numbers.Span, result.Span) ? operand.With(result) : null;
    }

    // What a function makes of two numbers, MOD(A2:A9-A2,7), of which there may be one for all of the others.
    ProductOperand? OfNumbers(Func<double, double, FormulaValue> map, FormulaNode one, FormulaNode other)
    {
        if (Work(one) is not {Error: null} left ||
            Work(other) is not {Error: null} right ||
            (left.IsSingle && right.IsSingle) ||
            !(left.IsSingle || right.IsSingle || IsAsLarge(left, right)) ||
            Numbers(left) is not { } first ||
            Numbers(right) is not { } second)
        {
            return null;
        }

        var size = left.IsSingle ? right : left;
        var result = Rent(size.Count);
        return NumberArrays.Work(map, first.Span, second.Span, result.Span) ? size.With(result) : null;
    }

    // The cells a text holds for.
    ProductOperand? Held(CallNode node)
    {
        var comparisons = new Comparisons(evaluator, this);
        if (!comparisons.TryRead(node) ||
            !comparisons.AreAlike(comparisons.All[0].Area))
        {
            return null;
        }

        var held = Rent(comparisons.Places);
        held.Span.Clear();
        foreach (var place in comparisons.Holding(0, comparisons.Places))
        {
            held.Span[place] = 1;
        }

        return ProductOperand.Of(comparisons.Size).With(held, true);
    }

    // How many rows meet the criteria that stand in each of others, COUNTIF(A$2:A9,A$2:A9).
    ProductOperand? Counted(CallNode call)
    {
        var comparisons = new Comparisons(evaluator, this);
        var ranges = new List<FormulaArea>();
        var criteria = new List<ProductOperand>();
        for (var index = 0; index + 1 < call.Arguments.Count; index += 2)
        {
            var asked = call.Arguments[index + 1];
            if (evaluator.Evaluate(call.Arguments[index]) is not {IsReference: true, Area: var range} ||
                asked is MissingNode ||
                (IsOperation(asked) && !comparisons.IsSingle(asked)
                    ? evaluator.Derived(asked) is { } derived ? ProductOperand.Of(derived) : null
                    : Work(asked)) is not { } criterion ||
                criterion is {IsSingle: false, Area: null})
            {
                return null;
            }

            ranges.Add(range);
            criteria.Add(criterion);
        }

        if (call.Arguments.Count % 2 != 0 ||
            evaluator.Counts(ranges, criteria) is not { } counts)
        {
            return null;
        }

        var area = criteria.Find(_ => _.Area != null).Area!.Value;
        var result = Rent(area.Rows);
        evaluator.WentThrough(counts.Fill(ranges[0].FirstRow, ranges[0].LastRow, area.FirstRow, result.Span));
        return ProductOperand.Of(area).With(result);
    }

    static bool IsRange(FormulaNode node) =>
        node is ReferenceNode or NameNode or StructuredNode;

    // Where each value of a column stands in one, MATCH(A$2:A9,A$2:A9,0).
    ProductOperand? Placed(FormulaNode wanted, FormulaNode range)
    {
        if (!IsRange(wanted) ||
            !IsRange(range) ||
            Work(wanted)?.Area is not { } values ||
            Work(range)?.Area is not { } area ||
            evaluator.Placed(values, area) is not { } found)
        {
            return null;
        }

        var places = Rent(values.Rows);
        found.CopyTo(places);
        FormulaError? error = null;
        foreach (ref var place in places.Span)
        {
            if (place < 0)
            {
                return null;
            }

            if (place == 0 ||
                place > area.Rows)
            {
                place = double.NaN;
                error = FormulaError.NotAvailable;
            }
        }

        return ProductOperand.Of(values).With(places) with {Error = error};
    }

    // How many numbers there are up to each of some limits and past the one before it.
    ProductOperand? Frequencies(FormulaNode data, FormulaNode limits)
    {
        if (IsRange(data) &&
            IsRange(limits))
        {
            return Frequencies(Work(data)?.Area, Work(limits)?.Area);
        }

        // An error is one for all of them where it is a number, and none of the limits where it is one of those.
        if (Listed(data) is not { } numbers ||
            Listed(limits) is not {Length: > 0} among)
        {
            return null;
        }

        var sorted = Rent(among.Length);
        among.CopyTo(sorted);
        var result = Rent(among.Length + 1);
        NumberArrays.Frequencies(numbers.Span, sorted.Span, result.Span);
        return new(default, null, result, false, result.Length, 1);
    }

    // The numbers that operators, MATCH and ROW make of ranges, or an IF picks, with nothing else among them.
    ReadOnlyMemory<double>? Listed(FormulaNode node)
    {
        if (node is CallNode {Name: "IF"})
        {
            var picked = evaluator.Book.Memory.Rent();
            try
            {
                if (!evaluator.IsArrayFormula ||
                    !TryPick(node, picked, out var error) ||
                    error != null)
                {
                    return null;
                }

                var list = Rent(picked.Count);
                CollectionsMarshal.AsSpan(picked).CopyTo(list.Span);
                return list;
            }
            finally
            {
                evaluator.Book.Memory.Return(picked);
            }
        }

        // Anything else would be worked out here, and then again where it is not to be had in numbers.
        return (IsRange(node) || IsOperation(node) || node is CallNode {Name: "MATCH" or "ROW"}) &&
               Work(node) is {IsSingle: false, Error: null} operand &&
               IsOfNumbers(operand)
            ? Numbers(operand)
            : null;
    }

    // The same of FREQUENCY(A$2:A9,A$2:A9), where the numbers are the limits. Past them all there are none, which is the
    // last.
    ProductOperand? Frequencies(FormulaArea? data, FormulaArea? limits)
    {
        if (data is not { } area ||
            limits != area ||
            evaluator.SizedBeside(area) is not var (numbers, within) ||
            within.To == within.From)
        {
            return null;
        }

        var result = Rent(within.To - within.From + 1);
        numbers.Frequencies(within, result.Span);
        result.Span[^1] = 0;
        return new(default, null, result, false, result.Length, 1);
    }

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
        // Any power there is of nothing would be a number.
        var error = left.Error ?? right.Error;
        if ((error != null && (op == "^" || (right.Error ?? error) != error)) ||
            Numbers(left) is not { } first ||
            Numbers(right) is not { } second)
        {
            return null;
        }

        var result = Rent(size.Count);
        var one = Stretched(left, first, size);
        var other = Stretched(right, second, size);
        if (NumberArrays.Work(op, one.Span, other.Span, result.Span))
        {
            return size.With(result);
        }

        // All that is added up is then an error, but an IF might pass over what is.
        return NumberArrays.IsDivided(op, one.Span, other.Span, result.Span, out var byZero) &&
               (!byZero || error is null or FormulaError.DivideByZero)
            ? size.With(result) with {Error = error ?? FormulaError.DivideByZero}
            : null;
    }

    // The numbers of one row there in each of the rows, or of one column in each of the columns. One number is taken
    // for all as it is.
    ReadOnlyMemory<double> Stretched(ProductOperand operand, ReadOnlyMemory<double> numbers, ProductOperand size)
    {
        if (numbers.Length == 1 ||
            numbers.Length == size.Count)
        {
            return numbers;
        }

        var stretched = Rent(size.Count);
        var from = numbers.Span;
        var into = stretched.Span;
        for (var row = 0; row < size.Rows; row++)
        {
            var across = into.Slice(row * size.Columns, size.Columns);
            if (operand.Rows == 1)
            {
                from.CopyTo(across);
            }
            else
            {
                across.Fill(from[row]);
            }
        }

        return stretched;
    }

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
            right.Logical ||
            left.Error != null ||
            right.Error != null)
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
        NumberArrays.Compare(op, Stretched(left, first, size).Span, Stretched(right, second, size).Span, result.Span);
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
            single.IsNumber | single.IsText)
        {
            if (evaluator.Index(area) is { } index)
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

            if (evaluator.Wide(area) is { } wide)
            {
                foreach (var place in wide.Places(single))
                {
                    numbers[place] = NumberArrays.Holds(op, 0);
                }

                return operand.With(result, true);
            }
        }

        if (evaluator.Compared(op, area, single) is { } known)
        {
            return operand.With(known, true);
        }

        foreach (var cell in Cells(area))
        {
            numbers[Place(area, cell)] = NumberArrays.Holds(op, FormulaCoercion.Compare(cell.Value, single));
        }

        return operand.With(result, true);
    }
}
