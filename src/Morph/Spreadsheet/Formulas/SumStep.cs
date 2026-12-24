/// <summary>
/// What adding some numbers does to a sum, one after the other and each time rounded as a double is, known
/// without adding them again. A sum depends on the order it is added in, and this keeps to the order.
///
/// Between one power of two and the next every double is a whole count of the same unit, 2^52 to 2^53 of
/// them, and to add a number is to add the count nearest to it: the same count whatever the sum is. Only
/// a number half a unit from two counts goes by the sum, to the even one, so by whether the sum is odd. So
/// what a stretch of numbers does is two counts, one for an even sum and one for an odd, with how far it
/// takes the sum on the way (<see cref="Least"/>, <see cref="Most"/>); and what two stretches do, one after
/// the other, comes from what each does (<see cref="Then"/>). It holds for the sums that stay between the
/// same powers of two all the way, and <see cref="TryAdd"/> refuses the others.
/// </summary>
/// <param name="Scale">The power of two the sum is above, as a double's exponent is written; <see cref="unknown"/> or <see cref="nothing"/>.</param>
/// <param name="Even">How many units an even sum goes up by.</param>
/// <param name="Odd">How many units an odd sum goes up by.</param>
/// <param name="Least">The least that either has gone up by after some number of them.</param>
/// <param name="Most">The most that either has gone up by after some number of them.</param>
readonly record struct SumStep(int Scale, long Even, long Odd, long Least, long Most)
{
    const int unknown = ScaledSum.None;
    const int nothing = -1;

    // Further than a sum can go within a scale, and what is put down for a stretch that goes further: more
    // than any other could bring back.
    const long furthest = 1L << 54;
    const long beyond = 1L << 60;

    /// <summary>What no numbers do, which is nothing to any sum.</summary>
    public static SumStep Nothing { get; } = new(nothing, 0, 0, 0, 0);

    /// <summary>Whether there are sums it holds for.</summary>
    public bool IsKnown => Scale != unknown;

    /// <summary>What some numbers do to a sum of a scale.</summary>
    public static SumStep Of(ReadOnlySpan<double> numbers, int scale)
    {
        if (scale == unknown)
        {
            // Nothing but 0s does nothing to a sum of any scale.
            return numbers.ContainsAnyExcept(0d) ? default : Nothing;
        }

        var units = ScaledSum.UnitsIn(scale);
        var (even, odd, lowestYet, highestYet) = (0L, 0L, beyond, -beyond);
        foreach (var number in numbers)
        {
            if (number == 0)
            {
                continue;
            }

            var count = number * units;
            if (Math.Abs(count) >= ScaledSum.Next)
            {
                return new(scale, 0, 0, -beyond, beyond);
            }

            // Half way between two counts it is rounded to the even one, and an odd sum goes to the other.
            var rounded = Math.Round(count);
            var toEven = (long) rounded;
            var toOdd = toEven + (long) ((count - rounded) * 2);
            even += (even & 1) == 0 ? toEven : toOdd;
            odd += (odd & 1) == 0 ? toOdd : toEven;
            lowestYet = Math.Min(lowestYet, Math.Min(even, odd));
            highestYet = Math.Max(highestYet, Math.Max(even, odd));
        }

        if (lowestYet > highestYet)
        {
            return Nothing;
        }

        return Within(scale, even, odd, lowestYet, highestYet);
    }

    /// <summary>What these numbers and then others do; not known unless both are of one scale.</summary>
    public SumStep Then(SumStep other)
    {
        if (Scale == nothing)
        {
            return other;
        }

        if (other.Scale == nothing)
        {
            return this;
        }

        if (Scale != other.Scale)
        {
            return default;
        }

        // An odd sum is still odd where an even count has been added to it.
        return Within(
            Scale,
            Even + ((Even & 1) == 0 ? other.Even : other.Odd),
            Odd + ((Odd & 1) == 0 ? other.Odd : other.Even),
            Math.Min(Least, Math.Min(Even, Odd) + other.Least),
            Math.Max(Most, Math.Max(Even, Odd) + other.Most));
    }

    static SumStep Within(int scale, long even, long odd, long lowestYet, long highestYet)
    {
        if (lowestYet < -furthest ||
            highestYet > furthest)
        {
            return new(scale, 0, 0, -beyond, beyond);
        }

        return new(scale, even, odd, lowestYet, highestYet);
    }

    /// <summary>
    /// Adds the numbers to a sum. False, with the sum as it was, when they have to be added one by one: the
    /// sum is of another scale, or may come to the end of its own on the way.
    /// </summary>
    public bool TryAdd(ref double sum)
    {
        if (Scale == nothing)
        {
            return true;
        }

        var scaled = ScaledSum.Of(sum);
        if (Scale == unknown ||
            Scale != scaled.Scale ||
            !scaled.Stays(Least, Most))
        {
            return false;
        }

        sum = scaled.Plus((scaled.Count & 1) == 0 ? Even : Odd).Value;
        return true;
    }
}
