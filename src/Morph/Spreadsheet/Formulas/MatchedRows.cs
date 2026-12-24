/// <summary>
/// The places where some conditions hold, one below the other, with what stands beside each. It is for formulas
/// that ask the same of the same cells and then each leave out rows of their own, <c>"&lt;&gt;"&amp;A2</c>, or
/// ask it of a range that starts in another row in each, <c>SUMIFS(C2:C$9,B2:B$9,B2)</c>: what either comes to is
/// what some runs of these places do (<see cref="Stretches"/>).
/// </summary>
sealed class MatchedRows
{
    readonly int[] places;
    readonly FormulaValue[]? values;
    readonly Stretches? stretches;
    long goneThrough;

    /// <param name="places">The places, in order.</param>
    /// <param name="values">What stands beside each, or null where they are only counted.</param>
    public MatchedRows(int[] places, FormulaValue[]? values)
    {
        this.places = places;
        this.values = values;
        if (values != null)
        {
            stretches = new(values.Length, Read);
        }
    }

    public int Count => places.Length;

    /// <summary>How many of them have been gone through so far, or what is as good as one.</summary>
    public long Work => goneThrough + (stretches?.Work ?? 0);

    /// <summary>What the ones from one place until another come to, but for some, which are in order.</summary>
    public ConditionalTally Tally(int from, int to, ReadOnlySpan<int> leftOut)
    {
        var tally = new ConditionalTally();
        var next = First(places, from);
        var end = First(places, to);
        foreach (var place in leftOut[First(leftOut, from)..First(leftOut, to)])
        {
            var index = next + First(places.AsSpan(next, end - next), place);
            if (index < end &&
                places[index] == place)
            {
                Add(next, index, ref tally);
                next = index + 1;
            }
        }

        goneThrough += leftOut.Length;
        Add(next, end, ref tally);
        return tally;
    }

    // Where the first that is no less than a place is among some in order.
    static int First(ReadOnlySpan<int> places, int place)
    {
        var index = places.BinarySearch(place);
        return index < 0 ? ~index : index;
    }

    void Add(int from, int to, ref ConditionalTally tally)
    {
        tally.Matched += to - from;
        if (from < to)
        {
            stretches?.Add(from, to, RangePart.Sum, ref tally.Values);
        }
    }

    int Read(int from, int to, ref RangeTally tally, List<double>? numbers)
    {
        goneThrough += to - from;
        var last = -1;
        for (var index = from; index < to; index++)
        {
            var value = values![index];
            tally.Add(value);
            if (value.IsNumber)
            {
                last = index;
                numbers?.Add(value.Number);
            }
        }

        return last;
    }
}
