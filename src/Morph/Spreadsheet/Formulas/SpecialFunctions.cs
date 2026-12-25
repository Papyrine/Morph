/// <summary>
/// The functions that statistics and engineering are worked out of and .NET has not got: the error function, and gamma and
/// beta with their incomplete kinds.
/// </summary>
static class SpecialFunctions
{
    const double tiny = 1e-300;
    const double nearest = 1e-16;

    /// <summary>Half the logarithm of two pi.</summary>
    public const double HalfLogTwoPi = 0.91893853320467274178;

    static readonly double[] erfNumerator = [3.16112374387056560, 113.864154151050156, 377.485237685302021, 3209.37758913846947, 0.185777706184603153];
    static readonly double[] erfDenominator = [23.6012909523441209, 244.024637934444173, 1282.61652607737228, 2844.23683343917062];

    static readonly double[] erfcNumerator =
    [
        0.564188496988670089, 8.88314979438837594, 66.1191906371416295, 298.635138197400131, 881.952221241769090, 1712.04761263407058,
        2051.07837782607147, 1230.33935479799725, 2.15311535474403846e-8
    ];

    static readonly double[] erfcDenominator =
    [
        15.7449261107098347, 117.693950891312499, 537.181101862009858, 1621.38957456669019, 3290.79923573345963, 4362.61909014324716,
        3439.36767414372164, 1230.33935480374942
    ];

    static readonly double[] tailNumerator = [0.305326634961232344, 0.360344899949804439, 0.125781726111229246, 0.0160837851487422766, 0.000658749161529837803, 0.0163153871373020978];
    static readonly double[] tailDenominator = [2.56852019228982242, 1.87295284992346047, 0.527905102951428412, 0.0605183413124413191, 0.00233520497626869185];

    /// <summary>The error function, by W. J. Cody's approximations.</summary>
    public static double Erf(double value)
    {
        var size = Math.Abs(value);
        if (size <= 0.46875)
        {
            var square = size > 1.11e-16 ? size * size : 0;
            var above = erfNumerator[4] * square;
            var below = square;
            for (var i = 0; i < 3; i++)
            {
                above = (above + erfNumerator[i]) * square;
                below = (below + erfDenominator[i]) * square;
            }

            return value * (above + erfNumerator[3]) / (below + erfDenominator[3]);
        }

        var rest = 1 - Tail(size);
        return value < 0 ? -rest : rest;
    }

    /// <summary>What the error function leaves of 1, to as many digits where that is next to nothing.</summary>
    public static double Erfc(double value)
    {
        if (Math.Abs(value) <= 0.46875)
        {
            return 1 - Erf(value);
        }

        return value < 0 ? 2 - Tail(-value) : Tail(value);
    }

    // Erfc past 0.46875.
    static double Tail(double size)
    {
        double result;
        if (size <= 4)
        {
            var above = erfcNumerator[8] * size;
            var below = size;
            for (var i = 0; i < 7; i++)
            {
                above = (above + erfcNumerator[i]) * size;
                below = (below + erfcDenominator[i]) * size;
            }

            result = (above + erfcNumerator[7]) / (below + erfcDenominator[7]);
        }
        else if (size > 26.6)
        {
            return 0;
        }
        else
        {
            var square = 1 / (size * size);
            var above = tailNumerator[5] * square;
            var below = square;
            for (var i = 0; i < 4; i++)
            {
                above = (above + tailNumerator[i]) * square;
                below = (below + tailDenominator[i]) * square;
            }

            result = square * (above + tailNumerator[4]) / (below + tailDenominator[4]);
            result = (0.56418958354775628695 - result) / size;
        }

        // The square in two parts, for its exponential to keep its last digits.
        var coarse = Math.Truncate(size * 16) / 16;
        return Math.Exp(-coarse * coarse) * Math.Exp(-(size - coarse) * (size + coarse)) * result;
    }

    static readonly double[] lanczos =
    [
        0.99999999999980993227684700473478, 676.520368121885098567009190444019, -1259.13921672240287047156078755283, 771.3234287776530788486528258894,
        -176.61502916214059906584551354, 12.507343278686904814458936853, -0.13857109526572011689554707, 9.984369578019570859563e-6, 1.50563273514931155834e-7
    ];

    // How far Riemann's zeta function of 2, 3 and on is above 1, over the same number.
    static readonly double[] zeta =
    [
        3.224670334241132182e-1, 6.735230105319809513e-2, 2.058080842778454787e-2, 7.385551028673985266e-3, 2.890510330741523285e-3, 1.192753911703260977e-3,
        5.096695247430424223e-4, 2.231547584535793797e-4, 9.945751278180853371e-5, 4.492623673813314170e-5, 2.050721277567069155e-5, 9.439488275268395903e-6,
        4.374866789907487804e-6, 2.039215753801366236e-6, 9.551412130407419832e-7, 4.492469198764566043e-7, 2.120718480555466586e-7, 1.004322482396809960e-7,
        4.769810169363980565e-8, 2.271109460894316491e-8, 1.083865921489695409e-8, 5.183475041970046655e-9, 2.483674543802478317e-9, 1.192140140586091207e-9,
        5.731367241678862013e-10, 2.759522885124233145e-10
    ];

    /// <summary>The logarithm of the gamma function of a number above 0.</summary>
    public static double LogGamma(double value)
    {
        // By its series around 2, which loses no digits where it comes to nearly nothing.
        if (value is > 0.5 and < 2.5)
        {
            var past = value < 1.5 ? value - 1 : value - 2;
            var sum = 0d;
            for (var i = zeta.Length - 1; i >= 0; i--)
            {
                sum = zeta[i] - past * sum;
            }

            return past * (0.42278433509846713939 + past * sum) - (value < 1.5 ? double.LogP1(past) : 0);
        }

        // Stirling's series, exact to the last digit from 10 up; below, what it takes to get there is divided out.
        var product = 1d;
        while (value < 10)
        {
            product *= value;
            value++;
        }

        var inverse = 1 / value;
        var square = inverse * inverse;
        var series = inverse * (1 / 12d - square * (1 / 360d - square * (1 / 1260d - square * (1 / 1680d - square * (1 / 1188d - square * (691 / 360360d - square * (1 / 156d)))))));
        return (value - 0.5) * Math.Log(value) - value + HalfLogTwoPi + series - Math.Log(product);
    }

    /// <summary>The gamma function, which is no number at 0 and at the whole numbers below it.</summary>
    public static double Gamma(double value)
    {
        if (value <= 0 &&
            value == Math.Floor(value))
        {
            return double.NaN;
        }

        if (value == Math.Floor(value) &&
            value <= 171)
        {
            var product = 1d;
            for (var i = 2; i < value; i++)
            {
                product *= i;
            }

            return product;
        }

        if (value < 0.5)
        {
            return Math.PI / (Math.Sin(Math.PI * value) * Gamma(1 - value));
        }

        value--;
        var sum = lanczos[0];
        for (var i = 1; i < lanczos.Length; i++)
        {
            sum += lanczos[i] / (value + i);
        }

        var shifted = value + 7.5;
        var half = Math.Pow(shifted, (value + 0.5) / 2);
        return 2.5066282746310005024 * half * Math.Exp(-shifted) * half * sum;
    }

    /// <summary>
    /// How much of the gamma function of a shape is below a number, from 0 to 1, or with <paramref name="above"/> how much
    /// is above it.
    /// </summary>
    public static double GammaPart(double shape, double value, bool above)
    {
        if (value <= 0)
        {
            return above ? 1 : 0;
        }

        var front = shape * Distributions.Poisson(shape, value);
        if (value < shape + 1)
        {
            var term = 1 / shape;
            var sum = term;
            for (var next = shape + 1; term > sum * nearest; next++)
            {
                term *= value / next;
                sum += term;
            }

            var below = Math.Min(sum * front, 1);
            return above ? 1 - below : below;
        }

        // A continued fraction, by Lentz's way.
        var b = value + 1 - shape;
        var c = 1 / tiny;
        var d = 1 / b;
        var result = d;
        for (var i = 1; i < 100000; i++)
        {
            var a = -i * (i - shape);
            b += 2;
            d = 1 / Kept(a * d + b);
            c = Kept(b + a / c);
            var step = d * c;
            result *= step;
            if (Math.Abs(step - 1) < nearest)
            {
                break;
            }
        }

        var past = Math.Min(result * front, 1);
        return above ? past : 1 - past;
    }

    static double Kept(double value) =>
        Math.Abs(value) < tiny ? tiny : value;

    /// <summary>The logarithm of the beta function of two numbers above 0.</summary>
    public static double LogBeta(double first, double second) =>
        LogGamma(first) + LogGamma(second) - LogGamma(first + second);

    /// <summary>How much of the beta function of two shapes is below a number from 0 to 1.</summary>
    /// <param name="first">The first shape.</param>
    /// <param name="second">The second.</param>
    /// <param name="value">The number.</param>
    /// <param name="rest">What the number leaves of 1, which the caller can know to more digits.</param>
    public static double BetaPart(double first, double second, double value, double rest)
    {
        if (value <= 0)
        {
            return 0;
        }

        if (rest <= 0)
        {
            return 1;
        }

        var front = first * second / (first + second) * Distributions.Binomial(first, first + second, value, rest);
        return value < (first + 1) / (first + second + 2)
            ? front * BetaFraction(first, second, value) / first
            : 1 - front * BetaFraction(second, first, rest) / second;
    }

    static double BetaFraction(double first, double second, double value)
    {
        var both = first + second;
        var c = 1d;
        var d = 1 / Kept(1 - both * value / (first + 1));
        var result = d;
        for (var i = 1; i < 100000; i++)
        {
            var twice = 2 * i;
            var a = i * (second - i) * value / ((first - 1 + twice) * (first + twice));
            d = 1 / Kept(1 + a * d);
            c = Kept(1 + a / c);
            result *= d * c;
            a = -(first + i) * (both + i) * value / ((first + twice) * (first + 1 + twice));
            d = 1 / Kept(1 + a * d);
            c = Kept(1 + a / c);
            var step = d * c;
            result *= step;
            if (Math.Abs(step - 1) < nearest)
            {
                break;
            }
        }

        return result;
    }
}
