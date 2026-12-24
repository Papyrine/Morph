/// <summary>
/// What some numbers are all a count of: the least power of two that is a digit of one of them, and what they
/// come to altogether, each without its sign. It tells whether adding and multiplying them ever rounds: whole
/// numbers do not, nor halves and quarters, as long as they are not too many, and amounts in cents do.
/// </summary>
readonly record struct WholeNumbers(int Unit, double Size)
{
    // A double's digits, and the power of two of its last one where its exponent is written as 0.
    const int digits = 53;
    const int bias = 1075;

    public static WholeNumbers Of(ReadOnlySpan<double> numbers)
    {
        var unit = int.MaxValue;
        var size = 0d;
        foreach (var number in numbers)
        {
            if (number == 0)
            {
                continue;
            }

            unit = Math.Min(unit, UnitOf(number));
            size += Math.Abs(number);
        }

        return new(unit, size);
    }

    // The power of two of a number's last digit that is not 0; a double's exponent counts its first.
    static int UnitOf(double number)
    {
        var bits = BitConverter.DoubleToInt64Bits(number);
        var exponent = (int) (bits >> 52) & 0x7FF;
        var mantissa = bits & 0xFFFFFFFFFFFFF;
        if (exponent > 0)
        {
            mantissa |= 1L << 52;
        }

        return Math.Max(exponent, 1) - bias + (int) long.TrailingZeroCount(mantissa);
    }

    /// <summary>
    /// Whether they come to the same added up in any order: they are no more of the unit altogether than a double
    /// holds, so that no sum of any of them is ever rounded. The sizes have then been added without rounding too.
    /// </summary>
    public bool AddUp =>
        Size == 0 ||
        Size < Math.ScaleB(1, Unit + digits);

    /// <summary>
    /// Whether the same is so once each has been multiplied by a number, so that what they come to by then is
    /// the number times what they come to now.
    /// </summary>
    public bool AddUpTimes(double factor)
    {
        if (!AddUp ||
            !double.IsFinite(factor))
        {
            return false;
        }

        if (Size == 0 ||
            factor == 0)
        {
            return true;
        }

        // Clear of where a double has fewer digits, and of where it ends.
        var unit = Unit + UnitOf(factor);
        return unit is > -1000 and < 900 &&
               Size * Math.Abs(factor) < Math.ScaleB(1, unit + digits);
    }

    /// <summary>So many numbers that are each what these are together.</summary>
    public WholeNumbers Times(int count) =>
        this with {Size = Size * count};
}
