/// <summary>
/// The comparisons of cells with one value, <c>(A2:A9=A2)*(B2:B9&gt;5)</c>, that a formula multiplies by or picks
/// its rows with, all of them of one size. A place is a cell's number in its range, counted along the rows from 0.
/// </summary>
sealed class Comparisons(FormulaEvaluator evaluator, ProductNumbers numbers)
{
    readonly List<ProductCondition> all = [];

    public IReadOnlyList<ProductCondition> All => all;

    /// <summary>A range of the size of every one.</summary>
    public FormulaArea Size { get; private set; }

    /// <summary>How many places there are.</summary>
    public int Places => Size.Rows * Size.Columns;

    /// <summary>Whether one asks for more or less than its value.</summary>
    public bool HasOrder => all.Exists(_ => IsOrder(_.Test));

    /// <summary>Whether one asks for any but its value, and it is known where that stands.</summary>
    public bool HasLeftOut => Enumerable.Range(0, all.Count).Any(IsLeftOut);

    /// <summary>Whether every one is for its value, so that a place holds for one set of values and no other.</summary>
    public bool AreEqual => all.TrueForAll(_ => _.Test == CriterionTest.Equal);

    /// <summary>
    /// Whether they are known to hold in no more than a few of the places, going to which costs less than comparing
    /// every place in plain numbers does: some fifteen times as much each.
    /// </summary>
    public bool AreFew => Fewest(0, Size.Rows, out var rows) >= 0 && rows.Length < Math.Max(Places / 16, RangeRun.Short);

    /// <summary>Takes in a comparison of cells with one value; false when it is of something else.</summary>
    public bool TryRead(FormulaNode node)
    {
        if (node is not BinaryNode binary ||
            ProductCondition.TestOf(binary.Operator) is not { } test)
        {
            return false;
        }

        var isLeft = IsSingle(binary.Left);
        var isRight = IsSingle(binary.Right);
        var side = isLeft ? binary.Right : binary.Left;
        if (isLeft == isRight ||
            side is CallNode {Name: "COUNTIF"} ||
            Cells(side) is not { } area ||
            numbers.Work(isLeft ? binary.Left : binary.Right) is not { } single)
        {
            return false;
        }

        all.Add(new(node, area, isLeft ? ProductCondition.Turned(test) : test, single.Single));
        return true;
    }

    // The cells that are compared, or that hold what an operator makes of some.
    FormulaArea? Cells(FormulaNode side) =>
        ProductNumbers.IsOperation(side) ? evaluator.Derived(side) : numbers.Work(side)?.Area;

    /// <summary>
    /// Leaves out the last one taken in where it is of one row, the headings of a table that the others are beside:
    /// it is one of the size of what they are multiplied by, and not of theirs.
    /// </summary>
    public bool TryDropHeadings()
    {
        if (all[^1].Area.Rows > 1)
        {
            return false;
        }

        all.RemoveAt(all.Count - 1);
        return true;
    }

    /// <summary>Whether something is one value, found without working anything out over a range.</summary>
    public bool IsSingle(FormulaNode node) =>
        node switch
        {
            UnaryNode {Operator: not "@"} unary => IsSingle(unary.Operand),
            PercentNode percent => IsSingle(percent.Operand),
            BinaryNode {Operator: not ":"} binary => IsSingle(binary.Left) && IsSingle(binary.Right),
            CallNode {Name: "COUNTIF", Arguments: [_, var criteria]} => IsSingle(criteria),
            _ => numbers.Work(node) is {IsSingle: true}
        };

    /// <summary>
    /// Whether all of them are of as many cells as a range is, without an error among them, and that is more than
    /// a few. What rests on TODAY or RAND in what is read makes the result rest on it too.
    /// </summary>
    public bool AreAlike(FormulaArea size)
    {
        Size = size;
        if (size.Rows < RangeRun.Short)
        {
            return false;
        }

        foreach (var condition in all)
        {
            if (condition.Area.Rows != size.Rows ||
                condition.Area.Columns != size.Columns ||
                condition.Value.IsError ||
                evaluator.Tally(condition.Area, RangePart.Counts).Error != null)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>Whether all of them hold in a place.</summary>
    public bool Hold(int place)
    {
        foreach (var condition in all)
        {
            if (!condition.Holds(OrderedConditions.Value(evaluator.Book, condition.Area, place)))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>The places all of them hold in, from one until another.</summary>
    public List<int> Holding(int from, int to)
    {
        var places = new List<int>();
        if (Fewest(from, to, out var rows) is var driver and >= 0)
        {
            evaluator.WentThrough(rows.Length);
            foreach (var row in rows)
            {
                var place = row - all[driver].Area.FirstRow;
                if (Hold(place))
                {
                    places.Add(place);
                }
            }

            return places;
        }

        evaluator.WentThrough(to - from);
        for (var place = from; place < to; place++)
        {
            if (Hold(place))
            {
                places.Add(place);
            }
        }

        return places;
    }

    /// <summary>The first place all of them hold in, or the last; -1 when there is none.</summary>
    public int First(bool last)
    {
        if (Fewest(0, Size.Rows, out var rows) is var driver and >= 0)
        {
            for (var index = 0; index < rows.Length; index++)
            {
                var place = rows[last ? rows.Length - 1 - index : index] - all[driver].Area.FirstRow;
                if (Hold(place))
                {
                    evaluator.WentThrough(index);
                    return place;
                }
            }

            evaluator.WentThrough(rows.Length);
            return -1;
        }

        for (var index = 0; index < Places; index++)
        {
            var place = last ? Places - 1 - index : index;
            if (Hold(place))
            {
                evaluator.WentThrough(index);
                return place;
            }
        }

        evaluator.WentThrough(Places);
        return -1;
    }

    /// <summary>
    /// The one whose rows an index knows, being with one number or text, the fewest where several are; -1 when
    /// none is.
    /// </summary>
    public int Fewest(int from, int to, out ReadOnlySpan<int> rows)
    {
        var fewest = -1;
        rows = [];
        for (var index = 0; index < all.Count; index++)
        {
            if (all[index].Test != CriterionTest.Equal ||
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

    /// <summary>What they ask, as parts of a key; for ranges that start where these do, how far down each goes left out.</summary>
    public IEnumerable<OrderedKey.Part> Key(bool starts) =>
        all.Select(_ => OrderedKey.Part.Of(_.Test.ToString(), _.Value, starts ? _.Area with {LastRow = 0} : _.Area));

    /// <summary>
    /// The same to be answered from rows in order, on ranges so much further down than they are written, of
    /// which the formula reads the places of a window.
    /// </summary>
    public OrderedConditions Conditions(int further, IReadOnlyList<OrderedKey.Part> rest, Func<int, FormulaValue> beside, (int From, int To)? window) =>
        new(
            evaluator,
            [
                .. Enumerable.Range(0, all.Count).Select(_ =>
                {
                    var condition = all[_];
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
            rest,
            () => Fewest(0, Size.Rows + further, out var rows) is var driver and >= 0 ? PlacesOf(rows, all[driver].Area) : null,
            beside,
            window);

    static int[] PlacesOf(ReadOnlySpan<int> rows, FormulaArea area)
    {
        var places = rows.ToArray();
        foreach (ref var place in places.AsSpan())
        {
            place -= area.FirstRow;
        }

        return places;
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

    bool IsLeftOut(int index) =>
        all[index].Test == CriterionTest.NotEqual &&
        IsIndexed(index);

    // Whether an index knows where the value of a comparison stands. It knows nothing of blank cells, which are
    // the same as a 0 and as an empty text.
    bool IsIndexed(int index)
    {
        var (_, area, _, value) = all[index];
        return value.IsNumber | value.IsText &&
               FormulaCoercion.Compare(FormulaValue.Blank, value) != 0 &&
               evaluator.Index(area) != null;
    }

    // The rows the value of a comparison stands in, from one row of the range, counted from 0, until another.
    ReadOnlySpan<int> Rows(int index, int from, int to)
    {
        var (_, area, _, value) = all[index];
        var known = evaluator.Index(area)!;
        var (first, last) = (area.FirstRow + from, area.FirstRow + to - 1);
        return value.IsNumber ? known.Rounded(value.Number, first, last) : known.Words(value.Text, first, last);
    }
}
