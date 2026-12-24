/// <summary>
/// Some rows in the order of several columns at once, and what those of them come to that are in a run of each:
/// <c>MAXIFS(D2:D9,A2:A9,"&gt;"&amp;A2,B2:B9,"&lt;"&amp;B2)</c>, or fewer columns over a range that runs to the
/// formula's own row, which is one more. Where the rows of a run stand is a bit for each place down the sheet
/// (<see cref="RankMarks"/>), and a row that is in all the runs has its bit in every one of them. So each
/// formula goes through a sixty-fourth as many words as there are rows, and none of the rows, unless it adds up
/// decimals. Those it goes through only where two of the orders are not that of the sheet: with one, what the
/// rows of a run do to a sum is known for sixty-four places at a time too (<see cref="RunSums"/>).
/// </summary>
sealed class OrderedSets
{
    readonly OrderedRows[] orders;
    readonly ulong[] marked;
    readonly ulong[] others;
    readonly MarkedValues? values;
    ulong[]? until;
    OrderedPairs? pairs;
    RunSums? sums;
    long wentThrough;

    /// <param name="orders">The same rows in each order, what is beside them with the first.</param>
    public OrderedSets(OrderedRows[] orders)
    {
        this.orders = orders;
        marked = new ulong[RankMarks.WordsFor(Count)];
        others = new ulong[marked.Length];
        values = orders[0].Numbers is { } numbers ? new(numbers, orders[0].Values) : null;
    }

    public OrderedRows this[int order] => orders[order];

    public int Orders => orders.Length;

    /// <summary>How many rows there are.</summary>
    public int Count => orders[0].Count;

    /// <summary>How many rows have been gone through for what was asked so far, or what is as good as one.</summary>
    public long Work => wentThrough + (values?.Work ?? 0) + (sums?.Work ?? 0);

    /// <summary>Whether what a function wants to know is had without adding up numbers one by one.</summary>
    public bool IsQuick(ConditionalKind kind) =>
        kind is ConditionalKind.Count or ConditionalKind.Min or ConditionalKind.Max ||
        IsPaired(kind) ||
        OutOfOrder() >= 0;

    // Whether two orders are enough to know it (OrderedPairs). How many numbers there are is not known where some
    // of what is beside the rows is not one.
    bool IsPaired(ConditionalKind kind) =>
        orders.Length == 2 &&
        kind is not (ConditionalKind.Min or ConditionalKind.Max) &&
        (orders[0].Numbers == null || (orders[0].AreNumbers && orders[0].IsWhole));

    /// <summary>What the rows come to that are in a run of every order, each from one row until another.</summary>
    public ConditionalTally Tally((int From, int To)[] runs, ConditionalKind kind)
    {
        if (Array.Exists(runs, _ => _.From >= _.To))
        {
            return default;
        }

        if (IsPaired(kind))
        {
            pairs ??= new(orders[0].Places.ToArray(), orders[1].Ranks, orders[0].IsWhole ? orders[0].Numbers : null);
            var (count, sum) = pairs.Both(runs[0], runs[1]);
            return new()
            {
                Matched = count,
                Values = kind == ConditionalKind.Count ? default : RangeTally.Of(count, sum)
            };
        }

        Mark(runs);
        var by = OutOfOrder();
        return new()
        {
            Matched = RankMarks.Count(marked),
            Values = values?.Tally(marked, kind, by < 0 ? null : () => Sum(by, runs[by])) ?? default
        };
    }

    /// <summary>What the numbers beside those rows come to, each multiplied by another first; all of them have to be numbers.</summary>
    public double Sum((int From, int To)[] runs, double factor)
    {
        if (values == null ||
            Array.Exists(runs, _ => _.From >= _.To))
        {
            return 0;
        }

        Mark(runs);
        return values.Sum(marked, factor);
    }

    // Marks the rows that are in every run.
    void Mark((int From, int To)[] runs)
    {
        wentThrough += marked.Length;
        orders[0].Marks.Mark(runs[0].From, runs[0].To, marked);
        for (var order = 1; order < orders.Length; order++)
        {
            orders[order].Marks.Mark(runs[order].From, runs[order].To, others);
            RankMarks.Keep(marked, others);
        }
    }

    // The one order that is not that of the sheet, or any where all of them are; -1 where there are more.
    int OutOfOrder()
    {
        var found = -1;
        for (var order = 0; order < orders.Length; order++)
        {
            if (orders[order].Marks.AreInOrder)
            {
                continue;
            }

            if (found >= 0)
            {
                return -1;
            }

            found = order;
        }

        return Math.Max(found, 0);
    }

    // What the numbers of the rows marked come to, which are those of a run of one order and of some places one
    // below the other.
    double Sum(int order, (int From, int To) run)
    {
        sums ??= new(orders[0].Numbers!, orders[order].Places);
        until ??= new ulong[marked.Length];
        orders[order].Marks.Mark(0, run.From, others);
        orders[order].Marks.Mark(0, run.To, until);
        return sums.Sum(others, until, marked);
    }
}
