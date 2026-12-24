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
/// Where the rows are multiplied by a value of the formula's own row as well, <c>(A2:A9&gt;A2)*C2:C9*D2</c>, what is
/// left is taken without it, and what that comes to is multiplied by it, as long as neither is ever rounded
/// (<see cref="WholeNumbers"/>). Decimals are, each its own way for each value, so every row where the comparisons
/// hold is multiplied and added.
///
/// A table can be added up beside comparisons of one column, <c>(A2:A9=A2)*C2:F9</c>, each row of it then being so
/// many numbers and not one (<see cref="ProductTerms.Each"/>).
///
/// It gives up, with null, where the formula is anything else or something in it is not a number: that is
/// <see cref="ProductNumbers"/>'s to see to, in the end, which has seen that all of it is worked out.
/// </summary>
sealed class OrderedProduct(FormulaEvaluator evaluator, ProductNumbers numbers, FunctionArguments args) :
    IConditionalRows
{
    readonly Comparisons comparisons = new(evaluator, numbers);

    // What is left without the comparisons, as parts of a key: each operator after what it is between.
    List<OrderedKey.Part> rest = [];

    // The single values that all else might be multiplied by, and the one that it is.
    readonly List<ProductFactor> factors = [];
    FormulaNode? factorNode;
    double factor = 1;

    // How many ranges have been come to. An argument with none is one value and not a column.
    int ranges;

    // What is left of each row, of ranges so much further down than they are written.
    ProductTerms left = new([]);
    int leftFurther;

    public double? Sum()
    {
        if (!Read())
        {
            return null;
        }

        TakeFactor();
        if (!comparisons.HasOrder)
        {
            return UnorderedSum();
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
            comparisons.AreFew)
        {
            return SumWhereHeld(terms);
        }

        return null;
    }

    // What the rows come to with no comparison for more or less, multiplied by the factor there is.
    double? UnorderedSum()
    {
        if (!TakeLeft())
        {
            return null;
        }

        if (factorNode == null)
        {
            return Unordered().Values.Sum;
        }

        if (left.AddUpTimes(factor, comparisons.Places))
        {
            // Added to nothing, as the first row would be, which makes a 0 of a -0.
            return 0 + Unordered().Values.Sum * factor;
        }

        if (comparisons.All.Count == 0)
        {
            return SumTimes(left.Of(0, comparisons.Places));
        }

        if (comparisons.AreFew)
        {
            return SumWhereHeld(left);
        }

        if (!comparisons.AreEqual)
        {
            return null;
        }

        var held = evaluator.Book.Memory.Held(Key());
        held.Reach(comparisons.Places, comparisons, left);
        return SumTimes(held.Until(comparisons.Places, left.Each));
    }

    double SumTimes(ReadOnlySpan<double> terms)
    {
        evaluator.WentThrough(terms.Length);
        var total = 0d;
        foreach (var term in terms)
        {
            total += term * factor;
        }

        return total;
    }

    /// <summary>
    /// What a function makes of the product as an array of an array formula, <c>MAX((A2:A9=A2)*B2:B9)</c>, with
    /// a 0 where a comparison does not hold. Null as well where a comparison is for more or less.
    /// </summary>
    public RangeTally? Tally()
    {
        if (!Read() ||
            comparisons.HasOrder ||
            !TakeLeft())
        {
            return null;
        }

        var held = Unordered();
        var tally = held.Values;
        tally.AddZeros((comparisons.Places - (int) held.Matched) * left.Each, !comparisons.Hold(comparisons.Places - 1));
        return tally;
    }

    bool Read()
    {
        for (var index = 0; index < args.Count; index++)
        {
            var before = ranges;
            var from = rest.Count;
            if (!ReadArgument(index) ||
                ranges == before)
            {
                return false;
            }

            Join(0, from);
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

    // Takes the value that is multiplied by last out of what is left, if there is one that is the formula's own.
    void TakeFactor()
    {
        if (factors is not [var (node, from, to, _)] ||
            numbers.Work(node) is not {IsSingle: true} single ||
            FormulaCoercion.ToNumber(single.Single, evaluator.Book.DateSystem) is not {IsNumber: true} number)
        {
            return;
        }

        // Ranges that run to the formula's own row are others in every row, and the factor is no less its own.
        OrderedKey.Part[] parts = [.. rest.Take(from), new("own"), .. rest.Skip(to)];
        if (!evaluator.Book.Memory.IsOwn(new([.. parts.Select(Started)]), number.Number))
        {
            return;
        }

        rest = [.. parts];
        factorNode = node;
        factor = number.Number;
    }

    // Finds what is left of each row, as far down as it goes on.
    bool TakeLeft()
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
            return false;
        }

        left = terms;
        return true;
    }

    // What is left of the rows comes to this with no comparison for more or less.
    ConditionalTally Unordered()
    {
        if (comparisons.Fewest(0, comparisons.Size.Rows, out var rows) >= 0 &&
            rows.Length <= RangeRun.Short)
        {
            var tally = new ConditionalTally();
            Add(0, comparisons.Places, ref tally);
            return tally;
        }

        return evaluator.Book.Memory.Product(Key()).Tally(this, comparisons.Places);
    }

    // All that the formula asks, but for how far down its ranges go; which counts where it is counted how often
    // each value stands in one.
    OrderedKey Key()
    {
        var isWhole = rest.Exists(_ => _.Role == counted);
        return new([.. comparisons.Key(!isWhole), .. isWhole ? rest : rest.Select(Started)]);
    }

    // The same of every range that starts where it does; one row is that and no more.
    static OrderedKey.Part Started(OrderedKey.Part part) =>
        part.Area.Rows == 1 ? part : part with {Area = part.Area with {LastRow = 0}};

    /// <summary>What so many places come to where some comparison is with a value that is not to be there.</summary>
    public ConditionalTally? Known(int rows) =>
        comparisons.HasLeftOut && left.Each == 1
            ? comparisons.Conditions(leftFurther, Rest(leftFurther), _ => FormulaValue.FromNumber(left[_]), (0, rows)).Matched()
            : null;

    /// <summary>Goes on with a tally from one place, counted from 0, until another.</summary>
    public void Add(int from, int to, ref ConditionalTally tally)
    {
        foreach (var place in comparisons.Holding(from, to))
        {
            tally.Matched++;
            foreach (var number in left.Of(place, 1))
            {
                tally.Values.Add(number);
            }
        }
    }

    // They are of as many places as the comparisons have, which the ranges they are made of need not be.
    ProductTerms? Terms(int further) =>
        evaluator.Book.Memory.Terms(
            new([.. Rest(further), new("size", new(0, 0, 0, comparisons.Size.Rows + further, comparisons.Size.Columns))]),
            () =>
            {
                var ones = comparisons.All.Select(_ => _.Node).ToList();
                if (factorNode != null)
                {
                    ones.Add(factorNode);
                }

                return numbers.Terms(args, ones, comparisons.Size, further);
            });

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
            if (area.Rows > 1)
            {
                further = Math.Min(further, evaluator.Book.SettledTo(area) - area.LastRow);
            }
        }

        return further;
    }

    // What the rows come to where a few of them are known to be all there can be, or they are in order.
    double? Sum(ProductTerms terms, int further)
    {
        if (comparisons.Fewest(0, comparisons.Size.Rows, out var rows) >= 0 &&
            rows.Length <= RangeRun.Short)
        {
            return SumWhereHeld(terms);
        }

        if (terms.Together(factor, comparisons.Places) is not { } together)
        {
            return null;
        }

        (int, int)? window = further == 0 ? null : (0, comparisons.Places);
        var conditions = comparisons.Conditions(further, Rest(further), _ => FormulaValue.FromNumber(together[_]), window);
        if (factorNode != null &&
            !terms.AddUpTimes(factor, comparisons.Places))
        {
            return conditions.Sum(factor);
        }

        // Added to nothing, as the first row would be, which makes a 0 of a -0.
        return 0 + conditions.Tally(ConditionalKind.Sum)?.Values.Sum * factor;
    }

    double SumWhereHeld(ProductTerms terms)
    {
        var total = 0d;
        foreach (var place in comparisons.Holding(0, comparisons.Places))
        {
            foreach (var number in terms.Of(place, 1))
            {
                total += number * factor;
            }
        }

        return total;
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
        if (numbers.Picked(node) is { } picked)
        {
            // Headings that hold for what is left of a table, or for none of it: no value to be multiplied by last.
            ranges++;
            return picked.Single.Number == 1 ? Add(holds) : ReadRest(picked);
        }

        switch (node)
        {
            case UnaryNode {Operator: "+"} plus:
                return Read(plus.Operand, isNumber);
            case UnaryNode {Operator: "-"} minus:
                return Read(minus.Operand, true) && Add(turned);
            case PercentNode percent:
                return Divide(percent.Operand) && Add("%");
            case BinaryNode {Operator: "*"} times:
                var from = rest.Count;
                if (!ReadSide(times.Left))
                {
                    return false;
                }

                var middle = rest.Count;
                if (!ReadSide(times.Right))
                {
                    return false;
                }

                Join(from, middle);
                return Add("*");
            case BinaryNode {Operator: "/"} over:
                return Divide(over.Left) && ReadRest(over.Right) && Add("/");
            case BinaryNode {Operator: "+" or "-", Right: NumberNode {Value: 0}} nothing:
                // (A2:A9>A2)+0, which is written to make it a number.
                return Read(nothing.Left, true) && Add("+0");
            case BinaryNode compared when comparisons.TryRead(compared):
                if (comparisons.TryDropHeadings())
                {
                    return isNumber && ReadRest(compared);
                }

                ranges++;
                return isNumber && Add(holds);
            default:
                return ReadRest(node);
        }
    }

    // Reads one side of a multiplication. Where there is no range in it, it is a value all else might be
    // multiplied by, and none of the values in it is.
    bool ReadSide(FormulaNode node)
    {
        var from = rest.Count;
        var before = ranges;
        if (!Read(node, true))
        {
            return false;
        }

        if (ranges == before)
        {
            factors.RemoveAll(_ => _.From >= from);

            // A number written in the formula is in all of them.
            if (node is not NumberNode)
            {
                factors.Add(new(node, from, rest.Count, 0));
            }
        }

        return true;
    }

    // Reads what is divided, which is rounded by it: nothing in it is multiplied by last.
    bool Divide(FormulaNode node)
    {
        var from = rest.Count;
        if (!Read(node, true))
        {
            return false;
        }

        factors.RemoveAll(_ => _.From >= from);
        return true;
    }

    // Multiplies what has been read from one part until another with what has been since. C2:C9*D2 is the same as
    // D2*C2:C9, but once it is multiplied by another range as well it is no longer (C2:C9*E2:E9)*D2, being rounded
    // in between.
    void Join(int from, int middle)
    {
        for (var index = factors.Count - 1; index >= 0; index--)
        {
            var known = factors[index];
            if (known.From < from ||
                !(known.From < middle ? HasMore(middle, rest.Count) : HasMore(from, middle)))
            {
                continue;
            }

            if (known.Others > 0)
            {
                factors.RemoveAt(index);
                continue;
            }

            factors[index] = known with {Others = 1};
        }
    }

    // Whether some parts are more than comparisons, which are 1 or 0, and a change of sign.
    bool HasMore(int from, int to) =>
        rest.FindIndex(from, to - from, _ => _.Role is not (holds or turned or "*" or "+0" or ",")) >= 0;

    // Reads a part of what is left, which is the same for two formulas where its ranges, its values and its
    // operators are.
    bool ReadRest(FormulaNode node)
    {
        switch (node)
        {
            case UnaryNode {Operator: not "@"} unary:
                return ReadRest(unary.Operand) && Add(unary.Operator == "-" ? turned : "plus");
            case PercentNode percent:
                return ReadRest(percent.Operand) && Add("%");
            case BinaryNode {Operator: not ":"} binary:
                return ReadRest(binary.Left) && ReadRest(binary.Right) && Add(binary.Operator);

            // How many times each value stands in a range, which SUMPRODUCT((A2:A9>A2)/COUNTIF(A2:A9,A2:A9))
            // ranks by without a gap, and every row of it would count again. It goes by its two arguments
            // alone, where many a function goes by the cell it is in as well.
            // The blank cells past the last one of the sheet are counted, and are not read.
            case CallNode {Name: "COUNTIF", Arguments: [var range, var criteria]} when !comparisons.IsSingle(criteria):
                rest.Add(new("as written", evaluator.Evaluate(range) is {IsReference: true} written ? written.Area : default));
                return ReadRest(range) && ReadRest(criteria) && Add(counted);
            default:
                return ReadRest(numbers.Work(node));
        }
    }

    const string cells = "cells";
    const string counted = "COUNTIF";
    const string holds = "holds";
    const string turned = "minus";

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
