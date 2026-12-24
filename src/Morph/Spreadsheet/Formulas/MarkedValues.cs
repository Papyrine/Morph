using System.Numerics;

/// <summary>
/// What stands beside some rows, and what it comes to for any of them, which are marked with a bit for each place
/// down the sheet (<see cref="RankMarks"/>). How many there are, the first error, the least and the largest are
/// had from the bits sixty-four at a time. A sum of decimals goes by the order it is added in, so each number
/// that is marked is still added for it, unless they are the rows of one run (<see cref="RunSums"/>).
/// </summary>
sealed class MarkedValues
{
    readonly double[] numbers;
    readonly FormulaValue[]? values;

    // Which of the values are numbers, and which errors, where some are not.
    readonly ulong[]? areNumbers;
    readonly ulong[]? areErrors;

    // The rows in the order of their numbers.
    RankMarks? bySize;

    /// <param name="numbers">The number beside each row, down the sheet, 0 for anything else.</param>
    /// <param name="values">What stands beside each, where some of it is not a number.</param>
    public MarkedValues(double[] numbers, FormulaValue[]? values)
    {
        this.numbers = numbers;
        this.values = values;
        if (values != null)
        {
            areNumbers = Mark(values, _ => _.IsNumber);
            areErrors = Array.Exists(values, _ => _.IsError) ? Mark(values, _ => _.IsError) : null;
        }
    }

    static ulong[] Mark(FormulaValue[] values, Func<FormulaValue, bool> isOne)
    {
        var marked = new ulong[RankMarks.WordsFor(values.Length)];
        for (var place = 0; place < values.Length; place++)
        {
            if (isOne(values[place]))
            {
                marked[place / RankMarks.Together] |= 1UL << (place % RankMarks.Together);
            }
        }

        return marked;
    }

    /// <summary>How many rows have been gone through so far, or what is as good as one.</summary>
    public long Work { get; private set; }

    /// <summary>What stands beside the rows marked, as far as a function wants to know it. The marks are of no use after it.</summary>
    /// <param name="rows">The rows.</param>
    /// <param name="kind">What is wanted.</param>
    /// <param name="sum">What adds their numbers up, where that is not to be done one by one.</param>
    public RangeTally Tally(Span<ulong> rows, ConditionalKind kind, Func<double>? sum)
    {
        Work += rows.Length;
        if (areErrors != null &&
            First(rows, areErrors) is var error and >= 0)
        {
            return RangeTally.Failed(values![error].Error);
        }

        var isFurthest = kind is ConditionalKind.Min or ConditionalKind.Max;
        var known = isFurthest ? 0 : sum?.Invoke();
        if (areNumbers != null)
        {
            RankMarks.Keep(rows, areNumbers);
        }

        var count = RankMarks.Count(rows);
        if (count == 0)
        {
            return default;
        }

        if (isFurthest)
        {
            var furthest = numbers[(bySize ??= new(BySize())).Furthest(rows, kind == ConditionalKind.Max)];
            return RangeTally.Of(count, least: furthest, most: furthest);
        }

        return RangeTally.Of(count, sum: known ?? Sum(rows, 1));
    }

    // The place of the first row that is marked twice, -1 when none is.
    static int First(ReadOnlySpan<ulong> rows, ulong[] others)
    {
        for (var index = 0; index < rows.Length; index++)
        {
            if ((rows[index] & others[index]) is var both and not 0)
            {
                return index * RankMarks.Together + BitOperations.TrailingZeroCount(both);
            }
        }

        return -1;
    }

    // The places in the order of the numbers in them, a -0 before a 0.
    int[] BySize()
    {
        var places = new int[numbers.Length];
        var keys = new long[numbers.Length];
        for (var place = 0; place < places.Length; place++)
        {
            places[place] = place;

            // The bits of a double are in the order of its size, but for those below nothing, which go back.
            var bits = BitConverter.DoubleToInt64Bits(numbers[place]);
            keys[place] = bits ^ ((bits >> 63) & long.MaxValue);
        }

        Array.Sort(keys, places);
        return places;
    }

    /// <summary>What the numbers of the rows marked come to added down the sheet, each multiplied by another first.</summary>
    public double Sum(ReadOnlySpan<ulong> rows, double factor)
    {
        Work += RankMarks.Count(rows);
        var sum = 0d;
        for (var index = 0; index < rows.Length; index++)
        {
            var from = index * RankMarks.Together;
            for (var left = rows[index]; left != 0; left &= left - 1)
            {
                sum += numbers[from + BitOperations.TrailingZeroCount(left)] * factor;
            }
        }

        return sum;
    }
}
