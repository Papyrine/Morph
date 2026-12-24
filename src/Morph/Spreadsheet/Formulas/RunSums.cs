using System.Numerics;

/// <summary>
/// What the numbers beside the rows of any run of an order come to, added not in that order but down the sheet,
/// and rounded at every step as adding them would be: the amounts between two days, or those over an amount in
/// the rows down to the formula's own.
///
/// The places are taken sixty-four together. Which of them are in the run says how many of them come before it in
/// the order and how many before its end, and those between are what is added: known, for a sum between two
/// powers of two (<see cref="ScaledSum"/>), from what the first so many of them do to it. A sixty-four through
/// which the sum passes a power of two, or with a number in it that goes by whether the sum is odd, is added one
/// by one.
/// </summary>
sealed class RunSums
{
    const int together = RankMarks.Together;

    // So many sixty-fours are worked out at once for a scale that comes up in one of them. A sum gets to most
    // scales in the first few.
    const int chunk = 16;

    // One number that does what is not known is counted as more units than sixty-four others could come to.
    const long unknown = 1L << 56;
    const long most = 1L << 50;

    readonly double[] numbers;

    // The places, each sixty-four of them in the order's order.
    readonly int[] places;

    // Which sixty-fours are all 0.
    readonly bool[] nothing;

    // For each scale and so many sixty-fours, what the first so many of each do.
    readonly Dictionary<int, Steps?[]> steps = [];
    readonly bool isUpward = true;

    /// <summary>For the first so many of each sixty-four, one more than there are, the units they go up by and down by.</summary>
    /// <param name="Up">The units up.</param>
    /// <param name="Down">The units down, null where nothing goes down.</param>
    sealed record Steps(long[] Up, long[]? Down);

    /// <param name="numbers">The numbers by their places.</param>
    /// <param name="order">For each row in the order its place.</param>
    public RunSums(double[] numbers, ReadOnlySpan<int> order)
    {
        this.numbers = numbers;
        places = new int[numbers.Length];
        nothing = new bool[RankMarks.WordsFor(numbers.Length)];
        Array.Fill(nothing, true);
        var filled = new int[nothing.Length];
        foreach (var place in order)
        {
            var word = place / together;
            places[word * together + filled[word]++] = place;
            nothing[word] &= numbers[place] == 0;
            isUpward &= numbers[place] >= 0;
        }
    }

    /// <summary>How many numbers have been added so far, or what is as good as one.</summary>
    public long Work { get; private set; }

    /// <summary>What the numbers of a run come to.</summary>
    /// <param name="before">The places of the rows before the run, a bit for each.</param>
    /// <param name="until">The places of the rows before its end.</param>
    /// <param name="marked">The places of the rows in it, and perhaps only those of some places one below the other.</param>
    public double Sum(ReadOnlySpan<ulong> before, ReadOnlySpan<ulong> until, ReadOnlySpan<ulong> marked)
    {
        var sum = 0d;
        var scaled = default(ScaledSum);
        var known = default(Steps);
        var last = -1;
        Work += marked.Length;
        for (var word = 0; word < marked.Length; word++)
        {
            var left = marked[word];
            if (left == 0 ||
                nothing[word])
            {
                continue;
            }

            if (scaled.Scale != ScaledSum.None &&
                left == (before[word] ^ until[word]))
            {
                if (known == null ||
                    word / chunk != last)
                {
                    last = word / chunk;
                    known = StepsOf(scaled.Scale, last);
                }

                var first = word % chunk * (together + 1);
                var (from, to) = (first + BitOperations.PopCount(before[word]), first + BitOperations.PopCount(until[word]));
                var up = known.Up[to] - known.Up[from];
                var down = known.Down == null ? 0 : known.Down[to] - known.Down[from];
                if (up < unknown &&
                    scaled.Stays(-down, up))
                {
                    scaled = scaled.Plus(up - down);
                    continue;
                }
            }

            if (scaled.Scale != ScaledSum.None)
            {
                sum = scaled.Value;
            }

            for (Work += BitOperations.PopCount(left); left != 0; left &= left - 1)
            {
                sum += numbers[word * together + BitOperations.TrailingZeroCount(left)];
            }

            var next = ScaledSum.Of(sum);
            if (next.Scale != scaled.Scale)
            {
                known = null;
            }

            scaled = next;
        }

        return scaled.Scale == ScaledSum.None ? sum : scaled.Value;
    }

    Steps StepsOf(int scale, int at)
    {
        if (!steps.TryGetValue(scale, out var all))
        {
            steps[scale] = all = new Steps?[(nothing.Length + chunk - 1) / chunk];
        }

        return all[at] ??= Find(scale, at * chunk);
    }

    Steps Find(int scale, int firstWord)
    {
        var words = Math.Min(chunk, nothing.Length - firstWord);
        var found = new Steps(new long[words * (together + 1)], isUpward ? null : new long[words * (together + 1)]);
        var units = ScaledSum.UnitsIn(scale);
        for (var word = 0; word < words; word++)
        {
            var first = (firstWord + word) * together;
            var (up, down) = (0L, 0L);
            for (var index = 0; index < Math.Min(together, places.Length - first); index++)
            {
                // Half way between two counts it goes by the sum.
                var exact = numbers[places[first + index]] * units;
                var rounded = Math.Round(exact);
                if (Math.Abs(exact) >= most ||
                    Math.Abs(exact - rounded) == 0.5)
                {
                    up += unknown;
                }
                else if (rounded > 0)
                {
                    up += (long) rounded;
                }
                else
                {
                    down -= (long) rounded;
                }

                var place = word * (together + 1) + index + 1;
                found.Up[place] = up;
                found.Down?[place] = down;
            }
        }

        Work += words * together;
        return found;
    }
}
