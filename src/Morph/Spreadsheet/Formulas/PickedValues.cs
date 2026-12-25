/// <summary>
/// The array an IF makes in an array formula where it compares cells with one value, <c>IF(A2:A9=A2,C2:C9)</c>, or
/// one IF within another, for a function that wants the numbers in it: <c>{=MAX(IF(A2:A9=A2,C2:C9))}</c> is what
/// MAXIFS was before there was one. The array is not made. The rows are found as they are for a SUMPRODUCT
/// (<see cref="Comparisons"/>), and one that asks the same again is given what it came to.
/// </summary>
sealed class PickedValues : IConditionalRows
{
    readonly FormulaEvaluator evaluator;
    readonly Comparisons comparisons;

    // What is picked where every comparison holds: cells, an array worked out of some, or one value.
    FormulaValue values;
    readonly List<OrderedKey.Part> parts = [];

    // Whether a 0 stands in the other places, or something no function takes for a number; null until it is known.
    bool? zeros;

    // Whether that is no more than an empty text.
    bool isEmpty = true;

    PickedValues(FormulaEvaluator evaluator, ProductNumbers numbers)
    {
        this.evaluator = evaluator;
        comparisons = new(evaluator, numbers);
    }

    /// <summary>Reads such an array, or gives null where it is some other or not all it reads has been worked out.</summary>
    public static PickedValues? Read(FormulaEvaluator evaluator, FormulaNode node)
    {
        if (node is not CallNode {Name: "IF"} ||
            !evaluator.IsArrayFormula ||
            !evaluator.Book.Remembers ||
            !evaluator.IsSettled(node))
        {
            return null;
        }

        using var numbers = new ProductNumbers(evaluator);
        var picked = new PickedValues(evaluator, numbers);
        return picked.Read(node) ? picked : null;
    }

    bool Read(FormulaNode node)
    {
        if (node is not CallNode {Name: "IF", Arguments: { } arguments})
        {
            return comparisons.AreAlike(comparisons.All[0].Area) && ReadValues(node);
        }

        return arguments.Count > 1 &&
               ReadOther(arguments.Count > 2 ? arguments[2] : null) &&
               ReadTest(arguments[0]) &&
               Read(arguments[1]);
    }

    // Some comparisons multiplied hold where they all do.
    bool ReadTest(FormulaNode node) =>
        node is BinaryNode {Operator: "*"} times
            ? ReadTest(times.Left) && ReadTest(times.Right)
            : comparisons.TryRead(node);

    bool ReadOther(FormulaNode? node)
    {
        bool? isZero = node switch
        {
            null or BooleanNode or TextNode => false,
            NumberNode {Value: 0} => true,
            _ => null
        };
        if (isZero == null ||
            (zeros != null && zeros != isZero))
        {
            return false;
        }

        zeros = isZero;
        isEmpty &= node is TextNode {Value: ""};
        return true;
    }

    bool ReadValues(FormulaNode node)
    {
        if (evaluator.Remembered(node) is { } array)
        {
            values = array.Values;
            parts.AddRange(array.Parts);
        }
        else if (ProductNumbers.IsOperation(node) ||
                 ProductNumbers.IsOfNumbers(evaluator, node) ||
                 node is CallNode {Name: "MATCH"})
        {
            // An array of its own in every formula, which ProductNumbers might pick from without a value for each.
            return false;
        }
        else
        {
            values = evaluator.Evaluate(node);
        }

        if (values.IsReference)
        {
            var area = evaluator.Bounded(values.Area);
            if (area.IsSingleCell)
            {
                values = evaluator.CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
            }
            else
            {
                values = FormulaValue.FromArea(area);
                parts.Add(new("cells", area));
                evaluator.Tally(area, RangePart.Counts);
                return area.Rows == comparisons.Size.Rows &&
                       area.Columns == comparisons.Size.Columns;
            }
        }

        if (values.IsArray)
        {
            return parts.Count > 0 &&
                   values.Array.GetLength(0) == comparisons.Size.Rows &&
                   values.Array.GetLength(1) == comparisons.Size.Columns;
        }

        parts.Add(OrderedKey.Part.Of("value", values));
        return true;
    }

    FormulaValue Beside(int place)
    {
        if (values.IsReference)
        {
            return OrderedConditions.Value(evaluator.Book, values.Area, place);
        }

        if (values.IsArray)
        {
            var (row, column) = Math.DivRem(place, comparisons.Size.Columns);
            return values.Array[row, column];
        }

        return values;
    }

    // All that is asked, but for how far down the ranges go where that is not to count.
    OrderedKey Key(bool starts) =>
        new([
            new("IF"),
            .. comparisons.Key(starts),
            .. starts ? parts.Select(_ => _.Started()) : parts
        ]);

    /// <summary>What a function that adds the numbers up, or looks for the least or the largest, makes of them.</summary>
    public RangeTally? Tally(ConditionalKind kind)
    {
        var last = comparisons.Places - 1;
        var held = comparisons.HasOrder
            // To count is to count the rows there, and not the numbers in them.
            ? comparisons.Conditions(0, parts, Beside, null).Tally(kind == ConditionalKind.Count ? ConditionalKind.Average : kind)
            : null;
        if (held is not {Values: var tally} ||
            !IsAll(ref tally, kind))
        {
            held = evaluator.Book.Memory.Product(Key(true)).Tally(this, comparisons.Places);
            tally = held.Value.Values;
        }

        if (zeros == true)
        {
            var isLast = !comparisons.Hold(last);
            if (!isLast &&
                !Beside(last).IsNumber)
            {
                // The last number is one of the 0s, or one before them.
                return null;
            }

            tally.AddZeros(comparisons.Places - (int) held.Value.Matched, isLast);
        }

        return tally;
    }

    // Whether what was found of the rows in order is all a function wants to know: COUNT goes past an error, and SUM
    // goes by the last number.
    bool IsAll(ref RangeTally tally, ConditionalKind kind) =>
        kind switch
        {
            ConditionalKind.Count => tally.Error == null,
            ConditionalKind.Sum or ConditionalKind.Average => tally.TryRound(Largest()),
            _ => true
        };

    // The size of the largest number there is to pick, or null where it is not known.
    double? Largest()
    {
        if (values.IsReference)
        {
            var all = evaluator.Tally(values.Area, RangePart.Counts);
            return Math.Max(Math.Abs(all.Least), Math.Abs(all.Most));
        }

        return values.IsArray ? null : Math.Abs(values.Number);
    }

    /// <summary>
    /// What is picked, from the first place to the last, for a function that takes no notice of an empty text; null
    /// where something else stands in the other places.
    /// </summary>
    public IEnumerable<FormulaValue>? Filled()
    {
        if (!isEmpty)
        {
            return null;
        }

        return comparisons.Holding(0, comparisons.Places).Select(Beside);
    }

    /// <summary>The numbers themselves, or null where a 0 stands in the other places.</summary>
    public PickedNumbers? Numbers()
    {
        if (zeros == true)
        {
            return null;
        }

        return evaluator.Book.Memory.Picked(Key(false), Pick) ?? Pick();
    }

    PickedNumbers Pick()
    {
        var numbers = new List<double>();
        foreach (var place in comparisons.Holding(0, comparisons.Places))
        {
            var value = Beside(place);
            if (value.IsError)
            {
                return new([], value.Error);
            }

            if (value.IsNumber)
            {
                numbers.Add(value.Number);
            }
        }

        return new([.. numbers], null);
    }

    /// <summary>What the first so many places come to where some comparison is with a value that is not to be there.</summary>
    public ConditionalTally? Known(int rows) =>
        comparisons.HasLeftOut ? comparisons.Conditions(0, parts, Beside, null).Matched() : null;

    /// <summary>Goes on with a tally from one place, counted from 0, until another.</summary>
    public void Add(int from, int to, ref ConditionalTally tally)
    {
        foreach (var place in comparisons.Holding(from, to))
        {
            tally.Matched++;
            tally.Values.Add(Beside(place));
        }
    }
}
