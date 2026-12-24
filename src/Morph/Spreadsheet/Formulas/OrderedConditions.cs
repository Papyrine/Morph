/// <summary>
/// Conditions of which some ask for more or less than an amount, <c>"&gt;"&amp;A2</c> or <c>A2:A9&gt;A2</c>, and
/// what stands where all of them hold, from the rows put in order once for all the formulas that differ in the
/// amounts alone (<see cref="OrderedRows"/>). SUMIFS and SUMPRODUCT both come to this, and part only in what
/// each takes a cell for.
///
/// A place is a cell's number in its range, counted along the rows from 0. Every cell read has to have been
/// worked out (<see cref="FormulaWorkbook.Settle"/>).
///
/// A range that runs to the formula's own row, <c>A$2:A9</c>, is another in every row. It is taken further
/// down, the same way in all of them, and then a place has to be one of the range's as it was written: one
/// more condition that holds for less than an amount.
/// </summary>
/// <param name="evaluator">What works the formula out.</param>
/// <param name="conditions">The conditions, their ranges all of one size.</param>
/// <param name="rest">What else tells one formula from another, as parts of a key.</param>
/// <param name="places">The places a condition is known to hold in, where one is, so that no others are gone through.</param>
/// <param name="beside">What stands in a place to be added up, or null where the places are only counted.</param>
/// <param name="running">How many places the formula reads where the ranges have been taken further, or null.</param>
sealed class OrderedConditions(
    FormulaEvaluator evaluator,
    IReadOnlyList<OrderedCondition> conditions,
    IReadOnlyList<OrderedKey.Part> rest,
    Func<int[]?> places,
    Func<int, FormulaValue>? beside,
    int? running = null)
{
    // The place among the conditions that stands for none.
    const int none = -1;

    readonly IReadOnlyList<OrderedCondition> conditions = running is { } reach
        ? [.. conditions, OrderedCondition.Before(reach)]
        : conditions;

    RangeMemory Memory => evaluator.Book.Memory;

    int Size => conditions[0].Area.Rows * conditions[0].Area.Columns;

    /// <summary>What the places come to, or null while they are better gone through.</summary>
    public ConditionalTally? Tally(ConditionalKind kind)
    {
        // One condition for each range some amounts are of: where two are of one they hold for one run of it.
        var orders = new List<int>();
        for (var index = 0; index < conditions.Count; index++)
        {
            var condition = conditions[index];
            if (condition.Limit != null &&
                !orders.Exists(_ => condition.IsOrderOf(conditions[_])))
            {
                orders.Add(index);
            }
        }

        var pairs = orders is [var one, var two]
            ? Memory.Pairs(KeyBut(one, two), () => Pairs(one, two))
            : null;
        if (kind is not (ConditionalKind.Count or ConditionalKind.Sum) &&
            pairs is {First.AreNumbers: false})
        {
            // Which of what is beside the rows are numbers is not known.
            pairs = null;
        }

        if (pairs is {IsKnown: true} &&
            kind is not (ConditionalKind.Min or ConditionalKind.Max))
        {
            return Both(pairs, orders, kind);
        }

        // Of the ranges with amounts in them one formula does not tell which has another in the next, so each
        // is tried with the others as they are. A range that is running has another in each.
        if (running == null)
        {
            foreach (var by in orders)
            {
                if (Memory.Ordered(KeyBut(by, none), () => Order(by, none).First, pairs != null) is { } order)
                {
                    var (from, to) = Run(order, by);
                    var before = order.Work;
                    var values = order.Values(from, to, kind);
                    evaluator.WentThrough(order.Work - before);
                    return new()
                    {
                        Matched = Math.Max(0, to - from),
                        Values = values
                    };
                }
            }
        }

        return pairs == null ? null : Both(pairs, orders, kind);
    }

    // What the places come to that are in a run of each of two orders. Decimals have to be added up for each
    // formula again, and the largest and the least found, for which having the runs still saves looking at
    // what is in a cell.
    ConditionalTally Both(OrderedPairs pairs, List<int> orders, ConditionalKind kind)
    {
        var first = Run(pairs.First, orders[0]);
        var second = Run(pairs.Second, orders[1]);
        var (count, sum) = pairs.Both(first, second);
        var tally = new ConditionalTally
        {
            Matched = count
        };
        if (count == 0)
        {
            return tally;
        }

        if (kind is ConditionalKind.Min or ConditionalKind.Max)
        {
            evaluator.WentThrough(pairs.First.Count);
            var furthest = pairs.Furthest(first, second, kind == ConditionalKind.Max);
            tally.Values = RangeTally.Of(count, least: furthest, most: furthest);
            return tally;
        }

        if (!pairs.IsKnown)
        {
            evaluator.WentThrough(pairs.First.Count);
            sum = pairs.Add(first, second);
        }

        tally.Values = RangeTally.Of(count, sum);
        return tally;
    }

    // All that the formula asks but for the amounts in one or two ranges.
    OrderedKey KeyBut(int one, int two)
    {
        var parts = new List<OrderedKey.Part>(conditions.Count + rest.Count);
        for (var index = 0; index < conditions.Count; index++)
        {
            var condition = conditions[index];
            parts.Add(IsOrderOf(index, one) || IsOrderOf(index, two)
                ? new("in order", condition.Area, (int) condition.Limit!.Value.Kind)
                : condition.Part);
        }

        parts.AddRange(rest);
        return new([.. parts]);
    }

    bool IsOrderOf(int index, int by) =>
        by != none &&
        conditions[index].IsOrderOf(conditions[by]);

    // The rows the amounts of one range hold for between them, from the first until the one after the last.
    (int From, int To) Run(OrderedRows order, int by)
    {
        var (from, to) = (0, order.Count);
        for (var index = by; index < conditions.Count; index++)
        {
            if (IsOrderOf(index, by))
            {
                var run = order.Holding(conditions[index].Test, conditions[index].Limit!.Value);
                from = Math.Max(from, run.From);
                to = Math.Min(to, run.To);
            }
        }

        return (from, to);
    }

    // Which error is the first in two orders at once is not known.
    OrderedPairs? Pairs(int one, int two)
    {
        var (first, second) = Order(one, two);
        return first.HasErrors ? null : new(first, second!);
    }

    // The places every other condition holds in, in the order of one range, or of each of two.
    (OrderedRows First, OrderedRows? Second) Order(int one, int two)
    {
        var known = places();
        var count = known?.Length ?? Size;
        evaluator.WentThrough(count);
        var keys = new List<FormulaValue>(count);
        var secondKeys = new List<FormulaValue>();
        var values = new List<FormulaValue>(beside == null ? 0 : count);
        for (var index = 0; index < count; index++)
        {
            var place = known == null ? index : known[index];
            if (KeyOf(one, place) is not { } key ||
                !Hold(place, one, two))
            {
                continue;
            }

            if (two != none)
            {
                if (KeyOf(two, place) is not { } secondKey)
                {
                    continue;
                }

                secondKeys.Add(secondKey);
            }

            keys.Add(key);
            if (beside != null)
            {
                values.Add(beside(place));
            }
        }

        return (new(keys, values), two == none ? null : new(secondKeys, []));
    }

    FormulaValue? KeyOf(int by, int place)
    {
        var condition = conditions[by];
        return condition.Ordered(Value(evaluator.Book, condition.Area, place), condition.Limit!.Value);
    }

    bool Hold(int place, int one, int two)
    {
        for (var index = 0; index < conditions.Count; index++)
        {
            if (!IsOrderOf(index, one) &&
                !IsOrderOf(index, two) &&
                !conditions[index].Holds(Value(evaluator.Book, conditions[index].Area, place)))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>What is in a place of a range.</summary>
    public static FormulaValue Value(FormulaWorkbook book, FormulaArea area, int place)
    {
        if (area == OrderedCondition.Places)
        {
            return FormulaValue.FromNumber(place);
        }

        var row = area.FirstRow + place / area.Columns;
        var column = area.FirstColumn + place % area.Columns;
        return book.Sheets[area.Sheet].Find(row, column)?.Value ?? FormulaValue.Blank;
    }
}
