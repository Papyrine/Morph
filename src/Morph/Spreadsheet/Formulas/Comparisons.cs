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
    public bool AreEqual => all.TrueForAll(_ => _.IsEqual);

    /// <summary>
    /// Whether they are known to hold in no more than a few of the places, going to which costs less than comparing
    /// every place in plain numbers does: some fifteen times as much each.
    /// </summary>
    public bool AreFew => Fewest(0, Size.Rows, out var count) >= 0 && count < Math.Max(Places / 16, RangeRun.Short);

    /// <summary>Takes in a comparison of cells with one value; false when it is of something else.</summary>
    public bool TryRead(FormulaNode node)
    {
        if (node is CallNode call)
        {
            return TryRead(call);
        }

        if (node is not BinaryNode binary ||
            ProductCondition.TestOf(binary.Operator) is not { } test)
        {
            return false;
        }

        var isLeft = IsSingle(binary.Left);
        var isRight = IsSingle(binary.Right);
        var side = isLeft ? binary.Right : binary.Left;
        if (isLeft == isRight ||
            side is CallNode {Name: "COUNTIF" or "FREQUENCY"} ||
            Cells(side) is not { } area ||
            numbers.Work(isLeft ? binary.Left : binary.Right) is not { } single)
        {
            return false;
        }

        all.Add(new(node, side, area, isLeft ? ProductCondition.Turned(test) : test, single.Single));
        return true;
    }

    // A function that holds for a text or does not, where functions are worked out cell by cell.
    bool TryRead(CallNode call) =>
        evaluator.Work == ArrayWork.All &&
        call switch
        {
            {Name: "EXACT", Arguments: [var left, var right]} =>
                IsSingle(left) ? TryRead(call, right, left, ComparisonKind.Exact) : TryRead(call, left, right, ComparisonKind.Exact),
            {Name: "ISNUMBER", Arguments: [CallNode {Name: "SEARCH", Arguments: [var wanted, var within]}]} =>
                TryRead(call, within, wanted, ComparisonKind.Search),
            {Name: "ISNUMBER", Arguments: [CallNode {Name: "FIND", Arguments: [var wanted, var within]}]} =>
                TryRead(call, within, wanted, ComparisonKind.Find),
            _ => false
        };

    bool TryRead(CallNode call, FormulaNode side, FormulaNode text, ComparisonKind kind)
    {
        if (side is MissingNode ||
            text is MissingNode ||
            !IsSingle(text) ||
            IsSingle(side) ||
            Cells(side) is not { } area ||
            numbers.Work(text) is not { } single)
        {
            return false;
        }

        var value = FormulaCoercion.ToText(single.Single);
        all.Add(new(
            call,
            side,
            area,
            CriterionTest.Equal,
            value,
            kind,
            kind == ComparisonKind.Search && value.IsText ? evaluator.Anywhere(value.Text) : null));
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
            CallNode {Name: "FREQUENCY"} => false,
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
        if (from % Size.Columns == 0 &&
            to % Size.Columns == 0 &&
            Fewest(from / Size.Columns, to / Size.Columns, out _) is var driver and >= 0 &&
            TryFind(driver, from / Size.Columns, to / Size.Columns, out var known))
        {
            evaluator.WentThrough(known.Count);
            for (var index = 0; index < known.Count; index++)
            {
                var place = known[index];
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
        if (Fewest(0, Size.Rows, out _) is var driver and >= 0 &&
            TryFind(driver, 0, Size.Rows, out var known))
        {
            for (var index = 0; index < known.Count; index++)
            {
                var place = known[last ? known.Count - 1 - index : index];
                if (Hold(place))
                {
                    evaluator.WentThrough(index);
                    return place;
                }
            }

            evaluator.WentThrough(known.Count);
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
    /// The one whose places in some rows an index knows, being with one number or text, and how many there are at
    /// most; the one of the fewest where several are, and -1 when none is.
    /// </summary>
    public int Fewest(int from, int to, out int count)
    {
        var fewest = -1;
        count = 0;
        for (var index = 0; index < all.Count; index++)
        {
            if (all[index].Test == CriterionTest.Equal &&
                Count(index, from, to) is { } places &&
                (fewest < 0 || places < count))
            {
                fewest = index;
                count = places;
            }
        }

        return fewest;
    }

    /// <summary>What they ask, as parts of a key; for ranges that start where these do, how far down each goes left out.</summary>
    public IEnumerable<OrderedKey.Part> Key(bool starts) =>
        all.Select(_ => OrderedKey.Part.Of(_.Role, _.Value, starts ? _.Area with {LastRow = 0} : _.Area));

    /// <summary>
    /// The same to be answered from rows in order, on ranges so much further down than they are written, of
    /// which the formula reads the places of a window.
    /// </summary>
    public OrderedConditions Conditions(int further, IReadOnlyList<OrderedKey.Part> rest, Func<int, FormulaValue> beside, (int From, int To)? window, int each = 1) =>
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
                        OrderedKey.Part.Of(condition.Role, condition.Value, area),
                        condition.Holds,
                        // A blank cell is compared as the 0, the empty text or the FALSE that the value's kind makes it.
                        (cell, limit) => FormulaCoercion.Fill(cell, limit),
                        IsLeftOut(_) ? () => Known(_, area.Rows)! : null);
                })
            ],
            rest,
            () => Fewest(0, Size.Rows + further, out _) is var driver and >= 0 ? Known(driver, Size.Rows + further) : null,
            beside,
            window,
            each);

    int[]? Known(int index, int rows) =>
        TryFind(index, 0, rows, out var places) ? places.ToArray() : null;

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
        var condition = all[index];
        return CanStand(condition.Value) &&
               (evaluator.Index(condition.Area) != null || evaluator.Wide(condition.Area) != null);
    }

    static bool CanStand(FormulaValue value) =>
        value.IsNumber | value.IsText &&
        FormulaCoercion.Compare(FormulaValue.Blank, value) != 0;

    // In how many places a condition can hold, from one row, counted from 0, until another; null where no index knows.
    int? Count(int index, int from, int to)
    {
        var condition = all[index];
        if (condition.Area.Columns == 1)
        {
            return TryFind(index, from, to, out var places) ? places.Count : null;
        }

        return CanStand(condition.Value) ? Wide(condition, from, to)?.Count(condition.Value) : null;
    }

    WideIndex? Wide(ProductCondition condition, int from, int to) =>
        condition.Kind == ComparisonKind.Operator
            ? evaluator.Wide(condition.Area with {FirstRow = condition.Area.FirstRow + from, LastRow = condition.Area.FirstRow + to - 1})
            : null;

    // Those places, which are the ones the value of a comparison stands in. A text found in others may stand in some
    // of them and not in all.
    bool TryFind(int index, int from, int to, out HeldPlaces places)
    {
        places = default;
        var condition = all[index];
        var (area, value) = (condition.Area, condition.Value);
        if (!CanStand(value))
        {
            return false;
        }

        if (area.Columns > 1)
        {
            if (Wide(condition, from, to) is not { } wide)
            {
                return false;
            }

            places = new(wide.Places(value), -from * area.Columns);
            return true;
        }

        if (evaluator.Index(area) is not { } known)
        {
            return false;
        }

        var (first, last) = (area.FirstRow + from, area.FirstRow + to - 1);
        ReadOnlySpan<int> rows;
        switch (condition.Kind)
        {
            case ComparisonKind.Exact:
                rows = known.Exactly(value.Text, first, last);
                break;
            case ComparisonKind.Search or ComparisonKind.Find:
                if (!known.TryHold(value.Text, condition.Kind == ComparisonKind.Search, first, last, out rows))
                {
                    return false;
                }

                break;
            default:
                rows = value.IsNumber ? known.Rounded(value.Number, first, last) : known.Words(value.Text, first, last);
                break;
        }

        places = new(rows, area.FirstRow);
        return true;
    }
}
