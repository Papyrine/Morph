/// <summary>
/// Conditions of which some ask for more or less than an amount, <c>"&gt;"&amp;A2</c> or <c>A2:A9&gt;A2</c>, and
/// what stands where all of them hold, from the rows put in order once for all the formulas that differ in the
/// amounts alone (<see cref="OrderedRows"/>). SUMIFS and SUMPRODUCT both come to this, and part only in what
/// each takes a cell for.
///
/// A place is a cell's number in its range, counted along the rows from 0. Every cell read has to have been
/// worked out (<see cref="FormulaWorkbook.Settle"/>).
///
/// A range that runs to the formula's own row, <c>A$2:A9</c>, is another in every row, and so is one that starts
/// in it. It is taken further down, and up, the same way in all of them, and then a place has to be one of the
/// range's as it was written: one more condition that holds for less than an amount, and one for more.
///
/// Where no amount is asked for but a value is not to be there, <c>"&lt;&gt;"&amp;A2</c>, what tells the formulas
/// apart is the few rows it stands in (<see cref="MatchedRows"/>).
/// </summary>
/// <param name="evaluator">What works the formula out.</param>
/// <param name="conditions">The conditions, their ranges all of one size.</param>
/// <param name="rest">What else tells one formula from another, as parts of a key.</param>
/// <param name="places">The places a condition is known to hold in, where one is, so that no others are gone through.</param>
/// <param name="beside">What stands in a place to be added up, or null where the places are only counted.</param>
/// <param name="window">From which place until which the formula reads where the ranges have been taken further, or null.</param>
/// <param name="each">How many are added up in a place, one after the other, which are then counted so from the first.</param>
sealed class OrderedConditions(
    FormulaEvaluator evaluator,
    IReadOnlyList<OrderedCondition> conditions,
    IReadOnlyList<OrderedKey.Part> rest,
    Func<int[]?> places,
    Func<int, FormulaValue>? beside,
    (int From, int To)? window = null,
    int each = 1)
{
    readonly IReadOnlyList<OrderedCondition> conditions = window switch
    {
        (0, var to) => [.. conditions, OrderedCondition.Before(to)],
        var (from, to) => [.. conditions, OrderedCondition.From(from), OrderedCondition.Before(to)],
        null => conditions
    };

    RangeMemory Memory => evaluator.Book.Memory;

    int Size => conditions[0].Area.Rows * conditions[0].Area.Columns;

    // One condition for each range some amounts are of: where two are of one they hold for one run of it.
    List<int> Orders()
    {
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

        return orders;
    }

    /// <summary>
    /// What the numbers in the places come to with each multiplied by another first, or null on the same terms.
    /// Another factor makes another of every number, so each is gone to, though no others are.
    /// </summary>
    public double? Sum(double factor)
    {
        var orders = Orders();
        if (orders.Count == 0 ||
            Memory.Sets(KeyBut(orders), () => new([.. Order(orders)])) is not { } sets)
        {
            return null;
        }

        var before = sets.Work;
        var sum = sets.Sum(Runs(sets, orders), factor);
        evaluator.WentThrough(sets.Work - before);
        return sum;
    }

    /// <summary>What the places come to, or null while they are better gone through.</summary>
    public ConditionalTally? Tally(ConditionalKind kind)
    {
        var orders = Orders();
        var sets = orders.Count > 1 ? Memory.Sets(KeyBut(orders), () => new([.. Order(orders)])) : null;
        if (sets?.IsQuick(kind) == true)
        {
            return Within(sets, orders, kind);
        }

        // Of the ranges with amounts in them one formula does not tell which has another in the next, so each
        // is tried with the others as they are. A range that is running has another in each.
        if (window == null)
        {
            foreach (var by in orders)
            {
                if (Memory.Ordered(KeyBut([by]), () => Order([by])[0], sets != null) is { } order)
                {
                    var (from, to) = Run(order, by);
                    var before = order.Work;
                    var values = order.Tally(from, to, kind);
                    evaluator.WentThrough(order.Work - before);
                    return new()
                    {
                        Matched = Math.Max(0, to - from),
                        Values = values
                    };
                }
            }
        }

        return sets == null ? null : Within(sets, orders, kind);
    }

    // What the places come to that are in a run of each of several orders.
    ConditionalTally Within(OrderedSets sets, List<int> orders, ConditionalKind kind)
    {
        var before = sets.Work;
        var tally = sets.Tally(Runs(sets, orders), kind);
        evaluator.WentThrough(sets.Work - before);
        return tally;
    }

    (int From, int To)[] Runs(OrderedSets sets, List<int> orders) =>
        [.. orders.Select((by, index) => Run(sets[index], by))];

    /// <summary>
    /// The same where no amount is asked for, but in some rows a value is not to be there or the ranges start
    /// somewhere else in every formula. Null as well where the formulas have neither to tell them apart.
    /// </summary>
    public ConditionalTally? Matched()
    {
        var parts = new List<OrderedKey.Part>(conditions.Count + rest.Count);
        var leftOut = new List<int[]>();
        foreach (var condition in conditions)
        {
            if (condition.Area == OrderedCondition.Places)
            {
                continue;
            }

            if (condition.LeftOut is { } known)
            {
                leftOut.Add(known());
                continue;
            }

            parts.Add(condition.Part);
        }

        if (leftOut.Count == 0 &&
            window is not {From: > 0})
        {
            return null;
        }

        // The size is all there is to know where every range has a value left out.
        parts.Add(new("places", Number: Size));
        parts.AddRange(rest);
        if (Memory.Matched(new([.. parts]), Match) is not { } rows)
        {
            return null;
        }

        var (from, to) = window ?? (0, Size);
        var before = rows.Work;
        var tally = rows.Tally(from, to, leftOut.Count == 1 ? leftOut[0] : [.. leftOut.SelectMany(_ => _).Distinct().Order()]);
        evaluator.WentThrough(rows.Work - before);
        return tally;
    }

    // The places every condition holds in that is not of a value left out, nor of the places themselves.
    MatchedRows Match()
    {
        var asked = conditions.Where(_ => _.LeftOut == null && _.Area != OrderedCondition.Places).ToList();
        var known = places();
        var count = known?.Length ?? Size;
        evaluator.WentThrough(count);
        var matched = new List<int>(count);
        var values = new List<FormulaValue>(beside == null ? 0 : count);
        for (var index = 0; index < count; index++)
        {
            var place = known == null ? index : known[index];
            if (!asked.TrueForAll(_ => _.Holds(Value(evaluator.Book, _.Area, place))))
            {
                continue;
            }

            matched.Add(place);
            if (beside != null)
            {
                values.Add(beside(place));
            }
        }

        return new([.. matched], beside == null ? null : [.. values]);
    }

    // All that the formula asks but for the amounts in some ranges.
    OrderedKey KeyBut(List<int> orders)
    {
        var parts = new List<OrderedKey.Part>(conditions.Count + rest.Count);
        for (var index = 0; index < conditions.Count; index++)
        {
            var condition = conditions[index];
            if (condition.Area == OrderedCondition.Places &&
                index > 0 &&
                conditions[index - 1].Area == OrderedCondition.Places)
            {
                // A second limit on the place, in the same order.
                continue;
            }

            parts.Add(IsOrderOf(index, orders)
                ? new("in order", condition.Area, (int) condition.Limit!.Value.Kind)
                : condition.Part);
        }

        parts.AddRange(rest);
        return new([.. parts]);
    }

    bool IsOrderOf(int index, List<int> orders) =>
        orders.Exists(_ => conditions[index].IsOrderOf(conditions[_]));

    // The rows the amounts of one range hold for between them, from the first until the one after the last.
    (int From, int To) Run(OrderedRows order, int by)
    {
        var (from, to) = (0, order.Count);
        for (var index = by; index < conditions.Count; index++)
        {
            if (conditions[index].IsOrderOf(conditions[by]))
            {
                var run = order.Holding(conditions[index].Test, conditions[index].Limit!.Value);
                from = Math.Max(from, run.From);
                to = Math.Min(to, run.To);
            }
        }

        return (from, to);
    }

    // The places every other condition holds in, in the order of each of some ranges, with what stands beside
    // them in the first.
    List<OrderedRows> Order(List<int> orders)
    {
        var known = places();
        var count = known?.Length ?? Size;
        evaluator.WentThrough(count);
        var keys = orders.ConvertAll(_ => new List<FormulaValue>(count));
        var values = new List<FormulaValue>(beside == null ? 0 : count);
        var row = new FormulaValue[orders.Count];
        for (var index = 0; index < count; index++)
        {
            var place = known == null ? index : known[index];
            if (!Hold(place, orders) ||
                !HasKeys(place, orders, row))
            {
                continue;
            }

            for (var part = 0; part < each; part++)
            {
                for (var order = 0; order < row.Length; order++)
                {
                    // In the order of the places those of one stay as they are, and come before the next place.
                    keys[order].Add(part > 0 && conditions[orders[order]].Area == OrderedCondition.Places
                        ? FormulaValue.FromNumber(place + (double) part / each)
                        : row[order]);
                }

                if (beside != null)
                {
                    values.Add(beside(place * each + part));
                }
            }
        }

        return [.. keys.Select((key, order) => new OrderedRows(key, order == 0 ? values : []))];
    }

    bool HasKeys(int place, List<int> orders, FormulaValue[] keys)
    {
        for (var order = 0; order < keys.Length; order++)
        {
            if (KeyOf(orders[order], place) is not { } key)
            {
                return false;
            }

            keys[order] = key;
        }

        return true;
    }

    FormulaValue? KeyOf(int by, int place)
    {
        var condition = conditions[by];
        return condition.Ordered(Value(evaluator.Book, condition.Area, place), condition.Limit!.Value);
    }

    bool Hold(int place, List<int> orders)
    {
        for (var index = 0; index < conditions.Count; index++)
        {
            if (!IsOrderOf(index, orders) &&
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
