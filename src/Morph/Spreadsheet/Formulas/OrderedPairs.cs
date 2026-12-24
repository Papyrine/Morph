using System.Numerics;

/// <summary>
/// Some rows in the order of two columns at once: how many are in a run of the one and in a run of the other
/// as well, and what the numbers beside them come to.
///
/// The rows are taken in the first order and dealt out by where they are in the second, a binary digit at a
/// time from the highest: the ones with a 0 there, then the ones with a 1, each as they were. A run is still a
/// run on both sides of the deal, and how many 0s come before it says where. So there is a step for each digit
/// and not one for each row. That adds the numbers up in no order, and so only where no addition of them is
/// ever rounded (<see cref="OrderedRows.IsWhole"/>).
/// </summary>
sealed class OrderedPairs
{
    // For each digit, how many of the first so many rows have a 0 there; and once they are dealt out by it,
    // what the numbers of the first so many come to.
    readonly int[][] zeros;
    readonly double[][]? sums;

    /// <param name="places">For each row in the one order its place, which is no one else's to change.</param>
    /// <param name="ranks">For each place where it is in the other.</param>
    /// <param name="numbers">The number beside each place, where they are to be added up.</param>
    public OrderedPairs(int[] places, int[] ranks, double[]? numbers)
    {
        var count = places.Length;
        var digits = Digits(count);
        zeros = new int[digits][];
        if (numbers != null)
        {
            sums = new double[digits][];
        }

        var dealt = new int[count];
        for (var digit = digits - 1; digit >= 0; digit--)
        {
            var before = new int[count + 1];
            for (var index = 0; index < count; index++)
            {
                before[index + 1] = before[index] + 1 - ((ranks[places[index]] >> digit) & 1);
            }

            var (zero, one) = (0, before[count]);
            foreach (var place in places)
            {
                if (((ranks[place] >> digit) & 1) == 0)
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

    /// <summary>How many rows are in a run of each, neither of them empty, and where it is known what the numbers beside them come to.</summary>
    public (int Count, double Sum) Both((int From, int To) first, (int From, int To) second)
    {
        var (count, sum) = Under(first, second.To);
        var (less, lessSum) = Under(first, second.From);
        return (count - less, sum - lessSum);
    }

    /// <summary>Where in the second order the row of a run of the first is that has so many others of it before it there.</summary>
    public int At((int From, int To) run, int place)
    {
        var (from, to) = run;
        var rank = 0;
        for (var digit = zeros.Length - 1; digit >= 0; digit--)
        {
            var before = zeros[digit];
            var (zeroFrom, zeroTo) = (before[from], before[to]);
            if (place < zeroTo - zeroFrom)
            {
                (from, to) = (zeroFrom, zeroTo);
                continue;
            }

            place -= zeroTo - zeroFrom;
            rank |= 1 << digit;
            (from, to) = (before[^1] + from - zeroFrom, before[^1] + to - zeroTo);
        }

        return rank;
    }

    /// <summary>
    /// What <see cref="Both"/> does for the rows of a run of the first order that are among the first so many of the
    /// second. Where the last of those has a 1, the rows with a 0 are all among them, and the ones with a 1 are gone
    /// on with; where a 0, no 1 is.
    /// </summary>
    public (int Count, double Sum) Under((int From, int To) run, int limit)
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
