/// <summary>
/// The Bessel functions as Excel works them out: by polynomials good to some eight digits for the orders 0 and 1, and
/// from one order to the next for the others. Two of its coefficients are not the published ones, and they are here as
/// Excel has them, since its answers are what a workbook is held to.
/// </summary>
static class BesselFunctions
{
    // What takes the accuracy of going down the orders: how far past the one asked for to start.
    const double depth = 40;
    const double large = 1e10;
    const double twoOverPi = 0.636619772;
    const double quarterPi = 0.785398164;
    const double threeQuarterPi = 2.356194491;

    static readonly double[] firstZeroAbove = [57568490574, -13362590354, 651619640.7, -11214424.18, 77392.33017, -184.9052456];
    static readonly double[] firstZeroBelow = [57568490411, 1029532985, 9494680.718, 59272.64853, 267.8532712, 1];
    static readonly double[] firstOneAbove = [72362614232, -7895059235, 242396853.1, -2972611.439, 15704.4826, -30.16036606];
    static readonly double[] firstOneBelow = [144725228442, 2300535178, 18583304.74, 99447.43394, 376.9991397, 1];

    // Published as -0.1098628627e-2: two of Excel's digits changed places.
    static readonly double[] firstZeroCosine = [1, -0.1098628267e-2, 0.2734510407e-4, -0.2073370639e-5, 0.2093887211e-6];
    static readonly double[] firstZeroSine = [-0.1562499995e-1, 0.1430488765e-3, -0.6911147651e-5, 0.7621095161e-6, -0.934935152e-7];

    // Published with -0.3516396496e-4 once.
    static readonly double[] firstOneCosine = [1, 0.183105e-2, -0.3516396496e-4, -0.3516396496e-4, 0.2457520174e-5, -0.240337019e-6];
    static readonly double[] oneSine = [0.04687499995, -0.2002690873e-3, 0.8449199096e-5, -0.88228987e-6, 0.105787412e-6];

    static readonly double[] secondZeroAbove = [-2957821389, 7062834065, -512359803.6, 10879881.29, -86327.92757, 228.4622733];
    static readonly double[] secondZeroBelow = [40076544269, 745249964.8, 7189466.438, 47447.2647, 226.1030244, 1];
    static readonly double[] secondOneAbove = [-0.4900604943e13, 0.1275274390e13, -0.5153438139e11, 0.7349264551e9, -0.4237922726e7, 0.8511937935e4];
    static readonly double[] secondOneBelow = [0.2499580570e14, 0.4244419664e12, 0.3733650367e10, 0.2245904002e8, 0.1020426050e6, 0.3549632885e3, 1];
    static readonly double[] secondZeroSine = [1, -0.1098628627e-2, 0.2734510407e-4, -0.2073370639e-5, 0.2093887211e-6];
    static readonly double[] secondZeroCosine = [-0.1562499995e-1, 0.1430488765e-3, -0.6911147651e-5, 0.7621095161e-6, -0.934945152e-7];
    static readonly double[] secondOneSine = [1, 0.183105e-2, -0.3516396496e-4, 0.2457520174e-5, -0.240337019e-6];

    static readonly double[] modifiedZero = [1, 3.5156229, 3.0899424, 1.2067492, 0.2659732, 0.360768e-1, 0.45813e-2];
    static readonly double[] modifiedZeroPast = [0.39894228, 0.1328592e-1, 0.225319e-2, -0.157565e-2, 0.916281e-2, -0.2057706e-1, 0.2635537e-1, -0.1647633e-1, 0.392377e-2];
    static readonly double[] modifiedOne = [0.5, 0.87890594, 0.51498869, 0.15084934, 0.2658733e-1, 0.301532e-2, 0.32411e-3];
    static readonly double[] modifiedOnePast = [0.39894228, -0.3988024e-1, -0.362018e-2, 0.163801e-2, -0.1031555e-1, 0.2282967e-1, -0.2895312e-1, 0.1787654e-1, -0.420059e-2];
    static readonly double[] modifiedSecondZero = [-0.57721566, 0.42278420, 0.23069756, 0.3488590e-1, 0.262698e-2, 0.10750e-3, 0.74e-5];
    static readonly double[] modifiedSecondZeroPast = [1.25331414, -0.7832358e-1, 0.2189568e-1, -0.1062446e-1, 0.587872e-2, -0.251540e-2, 0.53208e-3];
    static readonly double[] modifiedSecondOne = [1, 0.15443144, -0.67278579, -0.18156897, -0.1919402e-1, -0.110404e-2, -0.4686e-4];
    static readonly double[] modifiedSecondOnePast = [1.25331414, 0.23498619, -0.3655620e-1, 0.1504268e-1, -0.780353e-2, 0.325614e-2, -0.68245e-3];

    /// <summary>The function of the first kind (J), of a whole order.</summary>
    public static double First(double value, int order)
    {
        if (order < 2)
        {
            return order == 0 ? FirstZero(value) : FirstOne(value);
        }

        var size = Math.Abs(value);
        if (size == 0)
        {
            return 0;
        }

        var result = size > order
            ? Climbed(FirstZero(size), FirstOne(size), size, order, -1)
            : FirstDown(size, order);
        return value < 0 && order % 2 == 1 ? -result : result;
    }

    /// <summary>The function of the second kind (Y), of a number above 0.</summary>
    public static double Second(double value, int order) =>
        order == 0 ? SecondZero(value) : Climbed(SecondZero(value), SecondOne(value), value, order, -1);

    /// <summary>The modified function of the first kind (I).</summary>
    public static double ModifiedFirst(double value, int order)
    {
        if (order < 2)
        {
            return order == 0 ? ModifiedZero(value) : ModifiedOne(value);
        }

        if (value == 0)
        {
            return 0;
        }

        // Down from past the order, where it can start from anything, and put right by what order 0 comes to.
        var twice = 2 / Math.Abs(value);
        var (after, found, current) = (0d, 0d, 1d);
        for (var i = 2 * (order + (int) Math.Sqrt(depth * order)); i > 0; i--)
        {
            (after, current) = (current, after + i * twice * current);
            if (Math.Abs(current) > large)
            {
                found /= large;
                current /= large;
                after /= large;
            }

            if (i == order)
            {
                found = after;
            }
        }

        var result = found * ModifiedZero(value) / current;
        return value < 0 && order % 2 == 1 ? -result : result;
    }

    /// <summary>The modified function of the second kind (K), of a number above 0.</summary>
    public static double ModifiedSecond(double value, int order) =>
        order == 0 ? ModifiedSecondZero(value) : Climbed(ModifiedSecondZero(value), ModifiedSecondOne(value), value, order, 1);

    // An order from the two before it, up from 0 and 1.
    static double Climbed(double zero, double one, double value, int order, int sign)
    {
        var (before, current) = (zero, one);
        for (var i = 1; i < order; i++)
        {
            (before, current) = (current, i * 2 / value * current + sign * before);
        }

        return current;
    }

    // The first kind where the order is not below the number, where going up would lose it.
    static double FirstDown(double value, int order)
    {
        var twice = 2 / value;
        var adding = false;
        var (after, found, sum, current) = (0d, 0d, 0d, 1d);
        for (var i = 2 * ((order + (int) Math.Sqrt(depth * order)) / 2); i > 0; i--)
        {
            (after, current) = (current, i * twice * current - after);
            if (Math.Abs(current) > large)
            {
                current /= large;
                after /= large;
                found /= large;
                sum /= large;
            }

            if (adding)
            {
                sum += current;
            }

            adding = !adding;
            if (i == order)
            {
                found = after;
            }
        }

        return found / (2 * sum - current);
    }

    static double FirstZero(double value)
    {
        var size = Math.Abs(value);
        if (size < 8)
        {
            var square = value * value;
            return Sum(firstZeroAbove, square) / Sum(firstZeroBelow, square);
        }

        var part = 8 / size;
        var angle = size - quarterPi;
        return Math.Sqrt(twoOverPi / size) *
               (Math.Cos(angle) * Sum(firstZeroCosine, part * part) - part * Math.Sin(angle) * Sum(firstZeroSine, part * part));
    }

    static double FirstOne(double value)
    {
        var size = Math.Abs(value);
        if (size < 8)
        {
            var square = value * value;
            return value * Sum(firstOneAbove, square) / Sum(firstOneBelow, square);
        }

        var part = 8 / size;
        var angle = size - threeQuarterPi;
        var result = Math.Sqrt(twoOverPi / size) *
                     (Math.Cos(angle) * Sum(firstOneCosine, part * part) - part * Math.Sin(angle) * Sum(oneSine, part * part));
        return value < 0 ? -result : result;
    }

    static double SecondZero(double value)
    {
        if (value < 8)
        {
            var square = value * value;
            return Sum(secondZeroAbove, square) / Sum(secondZeroBelow, square) + twoOverPi * FirstZero(value) * Math.Log(value);
        }

        var part = 8 / value;
        var angle = value - quarterPi;
        return Math.Sqrt(twoOverPi / value) *
               (Math.Sin(angle) * Sum(secondZeroSine, part * part) + part * Math.Cos(angle) * Sum(secondZeroCosine, part * part));
    }

    static double SecondOne(double value)
    {
        if (value < 8)
        {
            var square = value * value;
            return value * Sum(secondOneAbove, square) / Sum(secondOneBelow, square) +
                   twoOverPi * (FirstOne(value) * Math.Log(value) - 1 / value);
        }

        var part = 8 / value;
        var angle = value - threeQuarterPi;
        return Math.Sqrt(twoOverPi / value) *
               (Math.Sin(angle) * Sum(secondOneSine, part * part) + part * Math.Cos(angle) * Sum(oneSine, part * part));
    }

    static double ModifiedZero(double value)
    {
        var size = Math.Abs(value);
        return size < 3.75
            ? Sum(modifiedZero, value / 3.75 * (value / 3.75))
            : Math.Exp(size) / Math.Sqrt(size) * Sum(modifiedZeroPast, 3.75 / size);
    }

    static double ModifiedOne(double value)
    {
        var size = Math.Abs(value);
        var result = size < 3.75
            ? size * Sum(modifiedOne, value / 3.75 * (value / 3.75))
            : Math.Exp(size) / Math.Sqrt(size) * Sum(modifiedOnePast, 3.75 / size);
        return value < 0 ? -result : result;
    }

    static double ModifiedSecondZero(double value) =>
        value <= 2
            ? -Math.Log(value / 2) * ModifiedZero(value) + Sum(modifiedSecondZero, value * value / 4)
            : Math.Exp(-value) / Math.Sqrt(value) * Sum(modifiedSecondZeroPast, 2 / value);

    static double ModifiedSecondOne(double value) =>
        value <= 2
            ? Math.Log(value / 2) * ModifiedOne(value) + 1 / value * Sum(modifiedSecondOne, value * value / 4)
            : Math.Exp(-value) / Math.Sqrt(value) * Sum(modifiedSecondOnePast, 2 / value);

    static double Sum(double[] coefficients, double value)
    {
        var sum = 0d;
        for (var i = coefficients.Length - 1; i >= 0; i--)
        {
            sum = sum * value + coefficients[i];
        }

        return sum;
    }
}
