using System.Numerics;

/// <summary>
/// Some rows in the order of two columns at once: how many are in a run of the one and in a run of the other
/// as well, and what the numbers beside them come to.
///
/// The rows are taken in the first order and dealt out by where they are in the second, a binary digit at a
/// time from the highest: the ones with a 0 there, then the ones with a 1, each as they were. A run is still a
/// run on both sides of the deal, and how many 0s come before it says where. So there is a step for each digit
/// and not one for each row. That adds the numbers up in no order, and so only where no addition of them is
/// ever rounded (<see cref="OrderedRows.IsWhole"/>). Otherwise they have to be gone through.
/// </summary>
sealed class OrderedPairs
{
    // For each digit, how many of the first so many rows have a 0 there; and once they are dealt out by it,
    // what the numbers of the first so many come to.
    readonly int[][] zeros;
    readonly double[][]? sums;

    // Whether the second order is that of the sheet, so that a run from its first row is just so many rows.
    readonly bool isRunning;

    public OrderedRows First { get; }

    public OrderedRows Second { get; }

    /// <param name="first">The rows in one order, the numbers beside them with it where they are to be added up.</param>
    /// <param name="second">The same rows in another.</param>
    public OrderedPairs(OrderedRows first, OrderedRows second)
    {
        First = first;
        Second = second;
        var count = first.Count;
        var digits = Digits(count);
        zeros = new int[digits][];
        var numbers = first.Numbers;
        if (first.IsWhole)
        {
            sums = new double[digits][];
        }

        isRunning = true;
        for (var index = 0; index < count && isRunning; index++)
        {
            isRunning = second.Ranks[index] == index;
        }

        var places = first.Places.ToArray();
        var dealt = new int[count];
        for (var digit = digits - 1; digit >= 0; digit--)
        {
            var before = new int[count + 1];
            for (var index = 0; index < count; index++)
            {
                before[index + 1] = before[index] + 1 - ((second.Ranks[places[index]] >> digit) & 1);
            }

            var (zero, one) = (0, before[count]);
            foreach (var place in places)
            {
                if (((second.Ranks[place] >> digit) & 1) == 0)
                {
                    dealt[zero++] = place;
                }
                else
                {
                    dealt[one++] = place;
                }
            }

            (places, dealt) = (dealt, places);
            zeros[digit] = before;
            if (sums != null)
            {
                var upTo = new double[count + 1];
                for (var index = 0; index < count; index++)
                {
                    upTo[index + 1] = upTo[index] + numbers![places[index]];
                }

                sums[digit] = upTo;
            }
        }
    }

    static int Digits(int count) =>
        32 - BitOperations.LeadingZeroCount((uint) count);

    /// <summary>Whether what a run of each comes to is known without going through the rows.</summary>
    public bool IsKnown => First.Numbers == null || sums != null;

    /// <summary>What the numbers beside the rows in a run of each come to, added up down the sheet.</summary>
    public double Add((int From, int To) first, (int From, int To) second)
    {
        if (first.From >= first.To ||
            second.From >= second.To)
        {
            return 0;
        }

        if (isRunning &&
            second.From == 0)
        {
            return RowOrderSums.Add(First.Numbers.AsSpan(0, second.To), First.Ranks, first.From, first.To);
        }

        return RowOrderSums.Add(First.Numbers, First.Ranks, first.From, first.To, Second.Ranks, second.From, second.To);
    }

    /// <summary>The largest of the numbers beside the rows in a run of each, or the least; some row has to be.</summary>
    public double Furthest((int From, int To) first, (int From, int To) second, bool largest)
    {
        var ranks = First.Ranks;
        var otherRanks = Second.Ranks;
        var furthest = largest ? double.NegativeInfinity : double.PositiveInfinity;
        for (var place = 0; place < ranks.Length; place++)
        {
            // Few go further than all before them, so where most are is seldom looked at.
            var number = First.Numbers![place];
            if ((largest ? number >= furthest : number <= furthest) &&
                ranks[place] >= first.From &&
                ranks[place] < first.To &&
                otherRanks[place] >= second.From &&
                otherRanks[place] < second.To)
            {
                furthest = largest ? Math.Max(furthest, number) : Math.Min(furthest, number);
            }
        }

        return furthest;
    }

    /// <summary>How many rows are in a run of each, and where it is known what the numbers beside them come to.</summary>
    public (int Count, double Sum) Both((int From, int To) first, (int From, int To) second)
    {
        if (first.From >= first.To ||
            second.From >= second.To)
        {
            return default;
        }

        var (count, sum) = Under(first, second.To);
        var (less, lessSum) = Under(first, second.From);
        return (count - less, sum - lessSum);
    }

    // The same for the ones that are among the first so many of the second order. Where the last of those has a
    // 1, the rows with a 0 are all among them, and the ones with a 1 are gone on with; where a 0, no 1 is.
    (int Count, double Sum) Under((int From, int To) run, int limit)
    {
        var (from, to) = run;
        var (count, sum) = (0, 0d);
        for (var digit = zeros.Length - 1; digit >= 0; digit--)
        {
            var before = zeros[digit];
            var (zeroFrom, zeroTo) = (before[from], before[to]);
            if (((limit >> digit) & 1) == 0)
            {
                (from, to) = (zeroFrom, zeroTo);
                continue;
            }

            count += zeroTo - zeroFrom;
            if (sums != null)
            {
                sum += sums[digit][zeroTo] - sums[digit][zeroFrom];
            }

            (from, to) = (before[^1] + from - zeroFrom, before[^1] + to - zeroTo);
        }

        return (count, sum);
    }
}
