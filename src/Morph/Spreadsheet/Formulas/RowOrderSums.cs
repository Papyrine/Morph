/// <summary>
/// What the first so many of some numbers come to, in an order of their own, each time added up not in that
/// order but in the order of their places: the rows where one column is over an amount are its first so many
/// from the largest down, and what stands beside them is added from the top of the sheet.
///
/// Adding them up goes through every place. All the answers can be had for not much more than a few hundred of
/// them (<see cref="RowOrderSum"/>), and which will be asked for is not known, so each that has to be added up
/// puts as much work again into the others: no more than twice what was needed, whichever way it goes.
/// </summary>
/// <param name="numbers">The numbers by their places.</param>
/// <param name="places">The place of each in the order of their own.</param>
/// <param name="fromLast">Whether they are taken from the last in that order back.</param>
sealed class RowOrderSums(double[] numbers, int[] places, bool fromLast)
{
    // What the first so many come to, and NaN while that is not known.
    readonly double[] sums = Unknown(places.Length + 1);

    // The numbers put in so far, from the first in the order on, until all are.
    RowOrderSum? sum = new(numbers.Length);
    int reached;

    /// <summary>How many additions, or what is as good as one, it has taken so far.</summary>
    public long Work { get; private set; }

    static double[] Unknown(int count)
    {
        var sums = new double[count];
        Array.Fill(sums, double.NaN);
        sums[0] = 0;
        return sums;
    }

    /// <summary>What the first so many come to. <paramref name="ranks"/> is where in the order each place's number is.</summary>
    public double First(int count, int[] ranks)
    {
        if (double.IsNaN(sums[count]))
        {
            GoOn();
            if (double.IsNaN(sums[count]))
            {
                Work += numbers.Length;
                sums[count] = fromLast
                    ? Add(numbers, ranks, places.Length - count, places.Length)
                    : Add(numbers, ranks, 0, count);
            }
        }

        return sums[count];
    }

    void GoOn()
    {
        var work = 0;
        while (sum != null &&
               work < numbers.Length)
        {
            var place = fromLast ? places[^(reached + 1)] : places[reached];
            sum.Put(place, numbers[place]);
            reached++;
            sums[reached] = sum.Sum(ref work);
            if (reached == places.Length)
            {
                sum = null;
            }
        }

        Work += work;
    }

    /// <summary>
    /// Adds up, in the order of their places, the numbers from one rank until another. Which places those are
    /// is as good as random, so a number is made 0 where it is not one of them, which is as good as leaving it
    /// out, and there is no turn for the processor to guess wrong.
    /// </summary>
    public static double Add(ReadOnlySpan<double> numbers, ReadOnlySpan<int> ranks, int from, int to)
    {
        var total = 0d;
        long count = to - from;
        for (var place = 0; place < numbers.Length; place++)
        {
            // Less than none, and so all ones, where the rank is one of the count from the first.
            var within = ((uint) (ranks[place] - from) - count) >> 63;
            total += BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(numbers[place]) & within);
        }

        return total;
    }

    /// <summary>The same for the ones that are in another order as well from one rank until another.</summary>
    public static double Add(ReadOnlySpan<double> numbers, ReadOnlySpan<int> ranks, int from, int to, ReadOnlySpan<int> otherRanks, int otherFrom, int otherTo)
    {
        var total = 0d;
        long count = to - from;
        long otherCount = otherTo - otherFrom;
        for (var place = 0; place < numbers.Length; place++)
        {
            var within = (((uint) (ranks[place] - from) - count) & ((uint) (otherRanks[place] - otherFrom) - otherCount)) >> 63;
            total += BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(numbers[place]) & within);
        }

        return total;
    }
}
