/// <summary>
/// One number to the power of another as Excel works it out, asked over COM. A whole power is come to by
/// multiplying: the number is squared again and again, and the squares the power is made of are multiplied, from
/// the least up. One under nothing is 1 over that. So 1.0125^360 is 87.540995135674265 there and 87.54099513567402
/// by pow, whose square of a number is not always the number times itself either. A power of 10 is the number that
/// is written so, 1E+33, where multiplying gives 1.0000000000000001E+33.
///
/// Any other power is e to the logarithm times the power, and not pow's either: 8^(1/3) is 1.9999999999999998. Only
/// to the half it is the square root. A number under nothing has an odd root, (-8)^(1/3), and no other power that is
/// not whole.
/// </summary>
static class FormulaPower
{
    // Up to 2^32 Excel multiplies, and from there on it does not.
    const double most = uint.MaxValue;

    static readonly double[] tens =
        [.. Enumerable.Range(0, 309).Select(_ => double.Parse($"1E{_}", CultureInfo.InvariantCulture))];

    /// <summary>What <c>^</c> and POWER answer.</summary>
    public static FormulaValue Raise(double number, double power)
    {
        if (number == 0 &&
            power <= 0)
        {
            return FormulaValue.FromError(power == 0 ? FormulaError.Number : FormulaError.DivideByZero);
        }

        return FormulaValue.FromNumber(Of(number, power));
    }

    /// <summary>A number other than 0 to the power of another, or 0 to one over nothing; NaN where there is no such number.</summary>
    public static double Of(double number, double power)
    {
        var size = Math.Abs(power);
        double result;
        if (size <= most &&
            power == Math.Truncate(power))
        {
            result = Whole(number, (long) size);
        }
        else if (number < 0)
        {
            if (!IsOddRoot(size))
            {
                return double.NaN;
            }

            result = -Math.Exp(size * Math.Log(-number));
        }
        else if (size == 0.5)
        {
            result = Math.Sqrt(number);
        }
        else
        {
            result = Math.Exp(size * Math.Log(number));
        }

        return power < 0 ? 1 / result : result;
    }

    // Whether a power is 1 over an odd number, as that reads to fifteen digits: 0.333333333333333 is, and
    // 0.33333333333333 is not. Past an int there is none.
    static bool IsOddRoot(double power)
    {
        var root = FormulaCoercion.ToFifteenDigits(1 / power);
        return root < int.MaxValue &&
               root % 2 == 1;
    }

    static double Whole(double number, long power)
    {
        if (number == 10 &&
            power < tens.Length)
        {
            return tens[power];
        }

        var product = 1d;
        var square = number;
        for (var left = power; left > 0; left >>= 1)
        {
            if ((left & 1) != 0)
            {
                product *= square;
            }

            if (left > 1)
            {
                square *= square;
            }
        }

        return product;
    }
}
