/// <summary>
/// One number to the power of another as Excel works it out, asked over COM. A whole power is come to by
/// multiplying: the number is squared again and again, and the squares the power is made of are multiplied, from
/// the least up. One under nothing is 1 over that. So 1.0125^360 is 87.540995135674265 there and 87.54099513567402
/// by pow, whose square of a number is not always the number times itself either. A power of 10 is the number that
/// is written so, 1E+33, where multiplying gives 1.0000000000000001E+33.
/// </summary>
static class FormulaPower
{
    // Of 2^31 Excel still multiplies, and of 2^32 it no longer does.
    const double most = 1L << 31;

    static readonly double[] tens =
        [.. Enumerable.Range(0, 309).Select(_ => double.Parse($"1E{_}", CultureInfo.InvariantCulture))];

    /// <summary>A number other than 0 to the power of another, or 0 to one over nothing.</summary>
    public static double Of(double number, double power)
    {
        var size = Math.Abs(power);
        if (size > most ||
            power != Math.Truncate(power))
        {
            return Math.Pow(number, power);
        }

        var product = Whole(number, (long) size);
        return power < 0 ? 1 / product : product;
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
