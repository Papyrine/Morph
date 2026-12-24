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
/// It gives up, with null, where the formula is anything else or something in it is not a number: that is
/// <see cref="ProductNumbers"/>'s to see to, in the end, which has seen that all of it is worked out.
/// </summary>
sealed class OrderedProduct(FormulaEvaluator evaluator, ProductNumbers numbers, FunctionArguments args) :
    IConditionalRows
{
    readonly Comparisons comparisons = new(evaluator, numbers);

    // What is left without the comparisons, as parts of a key: each operator after what it is between.
    readonly List<OrderedKey.Part> rest = [];

    // How many ranges have been come to. An argument with none is one value and not a column.
    int ranges;

    // What is left of each row, of ranges so much further down than they are written.
    double[] left = [];
    int leftFurther;

    public double? Sum()
    {
        if (!Read())
        {
            return null;
        }

        if (!comparisons.HasOrder)
        {
            return Unordered()?.Values.Sum;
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
            comparisons.Fewest(0, comparisons.Size.Rows, out _) >= 0)
        {
            return SumWhereHeld(terms);
        }

        return null;
    }

    /// <summary>
    /// What a function makes of the product as an array of an array formula, <c>MAX((A2:A9=A2)*B2:B9)</c>, with
    /// a 0 where a comparison does not hold. Null as well where a comparison is for more or less.
    /// </summary>
    public RangeTally? Tally()
    {
        if (!Read() ||
            comparisons.HasOrder ||
            Unordered() is not { } held)
        {
            return null;
        }

        var tally = held.Values;
        tally.AddZeros(comparisons.Places - (int) held.Matched, !comparisons.Hold(comparisons.Places - 1));
        return tally;
    }

    bool Read()
    {
        for (var index = 0; index < args.Count; index++)
        {
            var before = ranges;
            if (!ReadArgument(index) ||
                ranges == before)
            {
                return false;
            }

            rest.Add(new(","));
        }

        if (!comparisons.AreAlike(comparisons.All.Count > 0 ? comparisons.All[0].Area : rest.Find(_ => _.Role == cells).Area))
        {
            return false;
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

    // What the rows come to with no comparison for more or less.
    ConditionalTally? Unordered()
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
        if (comparisons.Fewest(0, comparisons.Size.Rows, out var rows) >= 0 &&
            rows.Length <= RangeRun.Short)
        {
            var tally = new ConditionalTally();
            Add(0, comparisons.Places, ref tally);
            return tally;
        }

        // All that the formula asks, but for how far down its ranges go; which counts where it is counted how
        // often each value stands in one.
        var isWhole = rest.Exists(_ => _.Role == counted);
        var key = comparisons.Key(!isWhole).Concat(isWhole ? rest : rest.Select(_ => _ with {Area = _.Area with {LastRow = 0}}));
        return evaluator.Book.Memory.Product(new([.. key])).Tally(this, comparisons.Places);
    }

    /// <summary>What so many places come to where some comparison is with a value that is not to be there.</summary>
    public ConditionalTally? Known(int rows) =>
        comparisons.HasLeftOut
            ? comparisons.Conditions(leftFurther, Rest(leftFurther), _ => FormulaValue.FromNumber(Term(left, _)), (0, rows)).Matched()
            : null;

    /// <summary>Goes on with a tally from one place, counted from 0, until another.</summary>
    public void Add(int from, int to, ref ConditionalTally tally)
    {
        foreach (var place in comparisons.Holding(from, to))
        {
            tally.Matched++;
            tally.Values.Add(Term(left, place));
        }
    }

    double[]? Terms(int further) =>
        evaluator.Book.Memory.Terms(new([.. Rest(further)]), () => numbers.Terms(args, comparisons.All, comparisons.Size, further));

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
        foreach (var area in comparisons.All.Select(_ => _.Area).Concat(rest.Where(_ => _.Role == cells).Select(_ => _.Area)))
        {
            further = Math.Min(further, evaluator.Book.SettledTo(area) - area.LastRow);
        }

        return further;
    }

    // What the rows come to where a few of them are known to be all there can be, or they are in order.
    double? Sum(double[] terms, int further)
    {
        if (comparisons.Fewest(0, comparisons.Size.Rows, out var rows) >= 0 &&
            rows.Length <= RangeRun.Short)
        {
            return SumWhereHeld(terms);
        }

        (int, int)? window = further == 0 ? null : (0, comparisons.Places);
        return comparisons.Conditions(further, Rest(further), _ => FormulaValue.FromNumber(Term(terms, _)), window)
            .Tally(ConditionalKind.Sum)?.Values.Sum;
    }

    double SumWhereHeld(double[] terms)
    {
        var total = 0d;
        foreach (var place in comparisons.Holding(0, comparisons.Places))
        {
            total += Term(terms, place);
        }

        return total;
    }

    static double Term(double[] terms, int place) =>
        terms[terms.Length == 1 ? 0 : place];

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
            case BinaryNode compared when comparisons.TryRead(compared):
                ranges++;
                return isNumber && Add("holds");
            default:
                return ReadRest(node);
        }
    }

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
            case CallNode {Name: "COUNTIF", Arguments: [var range, var criteria]} when !comparisons.IsSingle(criteria):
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
