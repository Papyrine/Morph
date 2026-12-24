/// <summary>
/// A SUMPRODUCT that counts the rows where a column is over or under an amount, or adds something up in them:
/// <c>SUMPRODUCT((A2:A9&gt;A2)*(B2:B9="x")*C2:C9)</c>. Filled down a column each has an amount of its own and
/// all else is the same, so the rows are put in order once and none goes through them again
/// (<see cref="OrderedConditions"/>).
///
/// A row where a comparison that all is multiplied by does not hold comes to 0, and one where they all hold to
/// what is left with a 1 for each of them. What is left is the same in every formula and is worked out once
/// (<see cref="RangeMemory.Terms"/>). A comparison anywhere else is a part of it like any other.
///
/// Where no comparison asks for more or less, the formulas with the same values in them come to the same, or go
/// on from one another where their ranges run to their own row (<see cref="ConditionalRun"/>).
///
/// It gives up, with null, where the formula is anything else, something in it is not a number, or not all of it
/// is worked out: that is <see cref="ProductNumbers"/>'s to see to, in the end.
/// </summary>
sealed class OrderedProduct(FormulaEvaluator evaluator, ProductNumbers numbers, FunctionArguments args) :
    IConditionalRows
{
    readonly List<ProductCondition> conditions = [];

    // What is left without the conditions, as parts of a key: each operator after what it is between.
    readonly List<OrderedKey.Part> rest = [];

    // How many ranges have been come to. An argument with none is one value and not a column.
    int ranges;

    // The range that all are of the size of.
    FormulaArea size;

    // What is left of each row, of ranges so much further down than they are written.
    double[] left = [];
    int leftFurther;

    public double? Sum()
    {
        if (!IsSettled())
        {
            return null;
        }

        for (var index = 0; index < args.Count; index++)
        {
            var before = ranges;
            if (!ReadArgument(index) ||
                ranges == before)
            {
                return null;
            }

            rest.Add(new(","));
        }

        if (!AreConditions())
        {
            return null;
        }

        if (!conditions.Exists(_ => IsOrder(_.Test)))
        {
            return Unordered();
        }

        var terms = Terms(0);
        if (terms != null &&
            Sum(terms, 0) is { } sum)
        {
            return sum;
        }

        // Ranges that are others in every row are taken as far down as they go on.
        if (Further() is var further and > 0 &&
            Terms(further) is { } all)
        {
            if (Sum(all, further) is { } running)
            {
                return running;
            }

            terms = all;
        }

        if (terms != null &&
            Fewest(0, size.Rows, out var rows) is var driver and >= 0)
        {
            return Sum(driver, rows, terms);
        }

        return null;
    }

    // What it comes to with no comparison for more or less.
    double? Unordered()
    {
        leftFurther = Further();
        var terms = leftFurther > 0 ? Terms(leftFurther) : null;
        if (terms == null)
        {
            leftFurther = 0;
            terms = Terms(0);
        }

        if (terms == null)
        {
            return null;
        }

        left = terms;
        if (Fewest(0, size.Rows, out var rows) is var driver and >= 0 &&
            rows.Length <= RangeRun.Short)
        {
            return Sum(driver, rows, terms);
        }

        // All that the formula asks, but for how far down its ranges go; which counts where it is counted how
        // often each value stands in one.
        var parts = conditions.ConvertAll(_ => OrderedKey.Part.Of(_.Test.ToString(), _.Value, _.Area));
        parts.AddRange(rest);
        if (!rest.Exists(_ => _.Role == counted))
        {
            parts = parts.ConvertAll(_ => _ with {Area = _.Area with {LastRow = 0}});
        }

        return evaluator.Book.Memory.Product(new([.. parts])).Tally(this, size.Rows * size.Columns).Values.Sum;
    }

    /// <summary>What so many places come to where some comparison is with a value that is not to be there.</summary>
    public ConditionalTally? Known(int rows)
    {
        if (!Enumerable.Range(0, conditions.Count).Any(IsLeftOut))
        {
            return null;
        }

        return Conditions(left, leftFurther, (0, rows)).Matched();
    }

    /// <summary>Goes on with a tally from one place, counted from 0, until another.</summary>
    public void Add(int from, int to, ref ConditionalTally tally)
    {
        if (Fewest(from, to, out var rows) is var driver and >= 0)
        {
            evaluator.WentThrough(rows.Length);
            foreach (var row in rows)
            {
                Add(row - conditions[driver].Area.FirstRow, ref tally);
            }

            return;
        }

        evaluator.WentThrough(to - from);
        for (var place = from; place < to; place++)
        {
            Add(place, ref tally);
        }
    }

    void Add(int place, ref ConditionalTally tally)
    {
        foreach (var condition in conditions)
        {
            if (!condition.Holds(OrderedConditions.Value(evaluator.Book, condition.Area, place)))
            {
                return;
            }
        }

        tally.Values.Add(Term(left, place));
    }

    // Whether everything the formula reads has been worked out. To work something out here, before it would be
    // come to, could change what formulas that read one another come to.
    bool IsSettled()
    {
        for (var index = 0; index < args.Count; index++)
        {
            foreach (var area in evaluator.Areas(args.Node(index)))
            {
                if (!evaluator.Book.IsSettled(area))
                {
                    return false;
                }
            }
        }

        return true;
    }

    double[]? Terms(int further) =>
        evaluator.Book.Memory.Terms(new([.. Rest(further)]), () => numbers.Terms(args, conditions, size, further));

    // What is left with its ranges so many rows longer.
    IReadOnlyList<OrderedKey.Part> Rest(int further)
    {
        if (further == 0)
        {
            return rest;
        }

        return rest.ConvertAll(_ => _.Role == cells ? _ with {Area = ProductNumbers.Further(_.Area, further)} : _);
    }

    // How many rows further down every range goes on, as far as all is worked out. None where it is counted how
    // often each value stands in a range, which is something else in a longer one.
    int Further()
    {
        if (rest.Exists(_ => _.Role == counted))
        {
            return 0;
        }

        var further = int.MaxValue;
        foreach (var area in conditions.Select(_ => _.Area).Concat(rest.Where(_ => _.Role == cells).Select(_ => _.Area)))
        {
            further = Math.Min(further, evaluator.Book.SettledTo(area) - area.LastRow);
        }

        return further;
    }

    // What the rows come to where a few of them are known to be all there can be, or they are in order.
    double? Sum(double[] terms, int further)
    {
        var driver = Fewest(0, size.Rows, out var rows);
        if (driver >= 0 &&
            rows.Length <= RangeRun.Short)
        {
            return Sum(driver, rows, terms);
        }

        return Conditions(terms, further, further == 0 ? null : (0, size.Rows * size.Columns)).Tally(ConditionalKind.Sum)?.Values.Sum;
    }

    // The conditions on ranges so much further down than they are written, of which the formula reads some places.
    OrderedConditions Conditions(double[] terms, int further, (int From, int To)? window) =>
        new(
            evaluator,
            [
                .. Enumerable.Range(0, conditions.Count).Select(_ =>
                {
                    var condition = conditions[_];
                    var area = ProductNumbers.Further(condition.Area, further);
                    return new OrderedCondition(
                        area,
                        condition.Test,
                        Limit(condition),
                        OrderedKey.Part.Of(condition.Test.ToString(), condition.Value, area),
                        condition.Holds,
                        // A blank cell is compared as the 0, the empty text or the FALSE that the value's kind makes it.
                        (cell, limit) => FormulaCoercion.Fill(cell, limit),
                        IsLeftOut(_) ? () => PlacesOf(Rows(_, 0, area.Rows), area) : null);
                })
            ],
            Rest(further),
            () => Places(further),
            _ => FormulaValue.FromNumber(Term(terms, _)),
            window);

    // Adds up the rows one comparison is known to hold in where the others do as well.
    double Sum(int driver, ReadOnlySpan<int> rows, double[] terms)
    {
        evaluator.WentThrough(rows.Length);
        var total = 0d;
        foreach (var row in rows)
        {
            var place = row - conditions[driver].Area.FirstRow;
            var holds = true;
            for (var index = 0; index < conditions.Count && holds; index++)
            {
                holds = conditions[index].Holds(OrderedConditions.Value(evaluator.Book, conditions[index].Area, place));
            }

            if (holds)
            {
                total += Term(terms, place);
            }
        }

        return total;
    }

    static double Term(double[] terms, int place) =>
        terms[terms.Length == 1 ? 0 : place];

    // Whether all the comparisons are of as many cells, without an error among them. What rests on TODAY or RAND
    // in what is read makes the result rest on it too.
    bool AreConditions()
    {
        size = conditions.Count > 0 ? conditions[0].Area : rest.Find(_ => _.Role == cells).Area;
        if (size.Rows < RangeRun.Short)
        {
            return false;
        }

        foreach (var condition in conditions)
        {
            if (condition.Area.Rows != size.Rows ||
                condition.Area.Columns != size.Columns ||
                condition.Value.IsError ||
                evaluator.Tally(condition.Area, RangePart.Counts).Error != null)
            {
                return false;
            }
        }

        foreach (var part in rest)
        {
            if (part.Role == cells)
            {
                evaluator.Tally(part.Area, RangePart.Counts);
            }
        }

        return true;
    }

    static bool IsOrder(CriterionTest test) =>
        test is not (CriterionTest.Equal or CriterionTest.NotEqual);

    // The value a comparison holds for more or less than, or null when there is no one place for it among the
    // cells: a blank one beside a number is 0, and beside a text an empty one.
    FormulaValue? Limit(ProductCondition condition)
    {
        if (!IsOrder(condition.Test))
        {
            return null;
        }

        if (!condition.Value.IsBlank)
        {
            return condition.Value;
        }

        var tally = evaluator.Tally(condition.Area, RangePart.Counts);
        if (tally.Numbers == tally.Filled)
        {
            return FormulaValue.FromNumber(0);
        }

        return null;
    }

    int[]? Places(int further)
    {
        var driver = Fewest(0, size.Rows + further, out var rows);
        return driver < 0 ? null : PlacesOf(rows, conditions[driver].Area);
    }

    static int[] PlacesOf(ReadOnlySpan<int> rows, FormulaArea area)
    {
        var places = rows.ToArray();
        foreach (ref var place in places.AsSpan())
        {
            place -= area.FirstRow;
        }

        return places;
    }

    // The comparison whose rows an index knows, being with one number or text, the fewest where several are; -1
    // when none is.
    int Fewest(int from, int to, out ReadOnlySpan<int> rows)
    {
        var fewest = -1;
        rows = [];
        for (var index = 0; index < conditions.Count; index++)
        {
            if (conditions[index].Test != CriterionTest.Equal ||
                !IsIndexed(index))
            {
                continue;
            }

            var found = Rows(index, from, to);
            if (fewest < 0 ||
                found.Length < rows.Length)
            {
                fewest = index;
                rows = found;
            }
        }

        return fewest;
    }

    // Whether a comparison is for any other than one number or text, and an index knows where that stands.
    bool IsLeftOut(int index) =>
        conditions[index].Test == CriterionTest.NotEqual &&
        IsIndexed(index);

    // Whether an index knows where the value of a comparison stands. It knows nothing of blank cells, which are
    // the same as a 0 and as an empty text.
    bool IsIndexed(int index)
    {
        var (_, area, _, value) = conditions[index];
        return value.IsNumber | value.IsText &&
               FormulaCoercion.Compare(FormulaValue.Blank, value) != 0 &&
               evaluator.Index(area) != null;
    }

    // The rows the value of a comparison stands in, from one row of the range, counted from 0, until another.
    ReadOnlySpan<int> Rows(int index, int from, int to)
    {
        var (_, area, _, value) = conditions[index];
        var known = evaluator.Index(area)!;
        var (first, last) = (area.FirstRow + from, area.FirstRow + to - 1);
        return value.IsNumber ? known.Rounded(value.Number, first, last) : known.Words(value.Text, first, last);
    }

    // Reading the formula, down to the ranges and the values, from left to right as it would be worked out.

    bool ReadArgument(int index)
    {
        var node = args.Node(index);
        if (ProductNumbers.IsOperation(node))
        {
            return Read(node, false);
        }

        if (node is CallNode {Name: "COUNTIF"} counts)
        {
            return ReadRest(counts);
        }

        return ReadRest(numbers.Argument(args, index));
    }

    // Reads a part that everything else is multiplied by. A comparison is a number, and not a logical that
    // comes to nothing, only once something has been done to it.
    bool Read(FormulaNode node, bool isNumber)
    {
        switch (node)
        {
            case UnaryNode {Operator: "+"} plus:
                return Read(plus.Operand, isNumber);
            case UnaryNode {Operator: "-"} minus:
                return Read(minus.Operand, true) && Add("minus");
            case PercentNode percent:
                return Read(percent.Operand, true) && Add("%");
            case BinaryNode {Operator: "*"} times:
                return Read(times.Left, true) && Read(times.Right, true) && Add("*");
            case BinaryNode {Operator: "/"} over:
                return Read(over.Left, true) && ReadRest(over.Right) && Add("/");
            case BinaryNode {Operator: "+" or "-", Right: NumberNode {Value: 0}} nothing:
                // (A2:A9>A2)+0, which is written to make it a number.
                return Read(nothing.Left, true) && Add("+0");
            case BinaryNode compared when ProductCondition.TestOf(compared.Operator) is { } test && ReadCondition(compared, test):
                ranges++;
                return isNumber && Add("holds");
            default:
                return ReadRest(node);
        }
    }

    // Reads a comparison of cells with one value; false when it is some other, which is a part of what is left.
    bool ReadCondition(BinaryNode node, CriterionTest test)
    {
        var isLeft = IsSingle(node.Left);
        var isRight = IsSingle(node.Right);
        var side = isLeft ? node.Right : node.Left;
        if (isLeft == isRight ||
            ProductNumbers.IsOperation(side) ||
            side is CallNode {Name: "COUNTIF"} ||
            numbers.Work(side) is not {Area: { } area} ||
            numbers.Work(isLeft ? node.Left : node.Right) is not { } single)
        {
            return false;
        }

        conditions.Add(new(node, area, isLeft ? ProductCondition.Turned(test) : test, single.Single));
        return true;
    }

    // Whether something is one value, found without working anything out over a range.
    bool IsSingle(FormulaNode node) =>
        node switch
        {
            UnaryNode {Operator: not "@"} unary => IsSingle(unary.Operand),
            PercentNode percent => IsSingle(percent.Operand),
            BinaryNode {Operator: not ":"} binary => IsSingle(binary.Left) && IsSingle(binary.Right),
            CallNode {Name: "COUNTIF", Arguments: [_, var criteria]} => IsSingle(criteria),
            _ => numbers.Work(node) is {IsSingle: true}
        };

    // Reads a part of what is left, which is the same for two formulas where its ranges, its values and its
    // operators are.
    bool ReadRest(FormulaNode node)
    {
        switch (node)
        {
            case UnaryNode {Operator: not "@"} unary:
                return ReadRest(unary.Operand) && Add(unary.Operator == "-" ? "minus" : "plus");
            case PercentNode percent:
                return ReadRest(percent.Operand) && Add("%");
            case BinaryNode {Operator: not ":"} binary:
                return ReadRest(binary.Left) && ReadRest(binary.Right) && Add(binary.Operator);

            // How many times each value stands in a range, which SUMPRODUCT((A2:A9>A2)/COUNTIF(A2:A9,A2:A9))
            // ranks by without a gap, and every row of it would count again. It goes by its two arguments
            // alone, where many a function goes by the cell it is in as well.
            case CallNode {Name: "COUNTIF", Arguments: [var range, var criteria]} when !IsSingle(criteria):
                return ReadRest(range) && ReadRest(criteria) && Add(counted);
            default:
                return ReadRest(numbers.Work(node));
        }
    }

    const string cells = "cells";
    const string counted = "COUNTIF";

    bool ReadRest(ProductOperand? operand)
    {
        if (operand is {IsSingle: true} single)
        {
            rest.Add(OrderedKey.Part.Of("value", single.Single));
            return true;
        }

        if (operand is {Area: { } area})
        {
            rest.Add(new(cells, area));
            ranges++;
            return true;
        }

        return false;
    }

    bool Add(string op)
    {
        rest.Add(new(op));
        return true;
    }
}
