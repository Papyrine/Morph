/// <summary>
/// The distributions of statistics: how much of one is below a number, how dense it is there, and the number that so much
/// of it is below. What makes no sense is no number.
/// </summary>
static class Distributions
{
    const double root = 1.4142135623730950488;
    static readonly double logHalf = Math.Log(0.5);

    /// <summary>How much of the standard normal distribution is below a number.</summary>
    public static double Normal(double value) =>
        SpecialFunctions.Erfc(-value / root) / 2;

    public static double NormalDensity(double value) =>
        Math.Exp(-value * value / 2) / 2.5066282746310005024;

    /// <summary>The number that so much of the standard normal distribution is below.</summary>
    public static double NormalAt(double part)
    {
        if (part is not (> 0 and < 1))
        {
            return double.NaN;
        }

        // From the middle where it is near, for its digits not to be lost.
        if (Math.Abs(part - 0.5) <= 0.25)
        {
            var past = part - 0.5;
            return Solve(_ => (SpecialFunctions.Erf(_ / root) / 2 - past, NormalDensity(_)), past * 2.5, -1, 1);
        }

        var tail = Math.Min(part, 1 - part);
        var wanted = Math.Log(tail);
        var found = Solve(
            value =>
            {
                var below = Normal(value);
                return (Math.Log(below) - wanted, NormalDensity(value) / below);
            },
            -Math.Sqrt(-2 * wanted),
            -38.5,
            0);
        return part < 0.5 ? found : -found;
    }

    /// <summary>How much of Student's distribution is above a number of 0 or more.</summary>
    public static double StudentAbove(double value, double freedom)
    {
        var square = value * value;
        return double.IsInfinity(square) ? 0 : SpecialFunctions.BetaPart(freedom / 2, 0.5, freedom / (freedom + square), square / (freedom + square)) / 2;
    }

    public static double Student(double value, double freedom) =>
        value < 0 ? StudentAbove(-value, freedom) : 1 - StudentAbove(value, freedom);

    public static double StudentDensity(double value, double freedom) =>
        Math.Exp(SpecialFunctions.LogGamma((freedom + 1) / 2) - SpecialFunctions.LogGamma(freedom / 2) - (freedom + 1) / 2 * double.LogP1(value * value / freedom)) /
        Math.Sqrt(freedom * Math.PI);

    /// <summary>The number of 0 or more that so much of Student's distribution is as far from 0 as, on the two sides together.</summary>
    public static double StudentAt(double outside, double freedom)
    {
        if (outside is not (> 0 and <= 1) ||
            freedom < 1)
        {
            return double.NaN;
        }

        if (outside == 1)
        {
            return 0;
        }

        var (value, rest) = BetaAt(freedom / 2, 0.5, outside, 1 - outside);
        return Math.Sqrt(freedom * rest / value);
    }

    /// <summary>How dense the gamma distribution is at a number.</summary>
    public static double GammaDensity(double value, double shape, double scale)
    {
        if (value == 0)
        {
            return shape < 1 ? double.NaN : shape == 1 ? 1 / scale : 0;
        }

        return shape / value * Poisson(shape, value / scale);
    }

    /// <summary>The number that so much of the gamma distribution of a shape is below, and the rest above.</summary>
    public static double GammaAt(double shape, double below, double above)
    {
        if (below <= 0)
        {
            return below == 0 ? 0 : double.NaN;
        }

        if (above <= 0)
        {
            return double.NaN;
        }

        if (below <= SpecialFunctions.GammaPart(shape, shape, false))
        {
            var wanted = Math.Log(below);
            return Math.Exp(Solve(
                _ =>
                {
                    var value = Math.Exp(_);
                    var part = SpecialFunctions.GammaPart(shape, value, false);
                    return (Math.Log(part) - wanted, shape * Poisson(shape, value) / part);
                },
                Math.Min((wanted + SpecialFunctions.LogGamma(shape + 1)) / shape, Math.Log(shape)),
                -745,
                Math.Log(shape)));
        }

        var left = Math.Log(above);
        return Solve(
            _ =>
            {
                var part = SpecialFunctions.GammaPart(shape, _, true);
                return (left - Math.Log(part), shape / _ * Poisson(shape, _) / part);
            },
            shape + Math.Sqrt(shape),
            shape,
            shape + 40 * Math.Sqrt(shape) + 1000);
    }

    public static double BetaDensity(double value, double first, double second) =>
        value == 0 ? first > 1 ? 0 : double.NaN :
        value == 1 ? second > 1 ? 0 : double.NaN :
        first * second / (first + second) * Binomial(first, first + second, value, 1 - value) / (value * (1 - value));

    /// <summary>
    /// The number from 0 to 1 that so much of the beta distribution of two shapes is below, and what it leaves of 1, each to
    /// all its digits.
    /// </summary>
    public static (double Value, double Left) BetaAt(double first, double second, double below, double above)
    {
        if (below <= 0 ||
            above <= 0)
        {
            return below < 0 || above < 0 ? (double.NaN, double.NaN) : below == 0 ? (0, 1) : (1, 0);
        }

        if (below > SpecialFunctions.BetaPart(first, second, 0.5, 0.5))
        {
            var left = LowerBetaAt(second, first, above);
            return (1 - left, left);
        }

        var found = LowerBetaAt(first, second, below);
        return (found, 1 - found);
    }

    // The same of a number that is no more than a half.
    static double LowerBetaAt(double first, double second, double below)
    {
        var wanted = Math.Log(below);
        return Math.Exp(Solve(
            _ =>
            {
                var value = Math.Exp(_);
                var part = SpecialFunctions.BetaPart(first, second, value, 1 - value);
                return (Math.Log(part) - wanted, first * second / (first + second) * Binomial(first, first + second, value, 1 - value) / ((1 - value) * part));
            },
            Math.Min((wanted + Math.Log(first) + SpecialFunctions.LogBeta(first, second)) / first, logHalf),
            -745,
            logHalf));
    }

    /// <summary>How much of Fisher's distribution is below a number, or with <paramref name="above"/> above it.</summary>
    public static double Fisher(double value, double first, double second, bool above)
    {
        var both = first * value + second;
        var (part, rest) = (first * value / both, second / both);
        return above
            ? SpecialFunctions.BetaPart(second / 2, first / 2, rest, part)
            : SpecialFunctions.BetaPart(first / 2, second / 2, part, rest);
    }

    public static double FisherDensity(double value, double first, double second)
    {
        if (value == 0)
        {
            return first < 2 ? double.NaN : first == 2 ? 1 : 0;
        }

        var both = first * value + second;
        return BetaDensity(first * value / both, first / 2, second / 2) * first * second / (both * both);
    }

    public static double FisherAt(double first, double second, double below, double above)
    {
        var (value, rest) = BetaAt(first / 2, second / 2, below, above);
        return second * value / (first * rest);
    }

    /// <summary>
    /// How likely so many of so many tries are to come off, each as likely as said, with what that leaves of 1. The two
    /// need not be whole. By C. Loader's way, which loses no digits where the numbers are large.
    /// </summary>
    public static double Binomial(double count, double tries, double part, double rest)
    {
        if (part <= 0 ||
            rest <= 0)
        {
            return count == (part <= 0 ? 0 : tries) ? 1 : 0;
        }

        if (count == 0)
        {
            return Math.Exp(tries * (part < 0.1 ? double.LogP1(-part) : Math.Log(rest)));
        }

        if (count == tries)
        {
            return Math.Exp(tries * (rest < 0.1 ? double.LogP1(-rest) : Math.Log(part)));
        }

        if (count < 0 ||
            count > tries)
        {
            return 0;
        }

        var others = tries - count;
        return Math.Exp(StirlingRest(tries) - StirlingRest(count) - StirlingRest(others) - Deviance(count, tries * part) - Deviance(others, tries * rest)) *
               Math.Sqrt(tries / (2 * Math.PI * count * others));
    }

    /// <summary>How likely a number is where so many are to be expected, by the same way.</summary>
    public static double Poisson(double count, double expected)
    {
        if (count == 0 ||
            expected == 0)
        {
            return count == 0 ? Math.Exp(-expected) : 0;
        }

        return Math.Exp(-StirlingRest(count) - Deviance(count, expected)) / Math.Sqrt(2 * Math.PI * count);
    }

    // What Stirling's formula leaves of the logarithm of a factorial.
    static double StirlingRest(double value)
    {
        if (value < 10)
        {
            return SpecialFunctions.LogGamma(value + 1) - (value + 0.5) * Math.Log(value) + value - SpecialFunctions.HalfLogTwoPi;
        }

        var inverse = 1 / value;
        var square = inverse * inverse;
        return inverse * (1 / 12d - square * (1 / 360d - square * (1 / 1260d - square * (1 / 1680d - square * (1 / 1188d - square * (691 / 360360d))))));
    }

    // value * log(value / expected) + expected - value, to all its digits where the two are close.
    static double Deviance(double value, double expected)
    {
        var apart = value - expected;
        if (Math.Abs(apart) >= 0.1 * (value + expected))
        {
            return value * Math.Log(value / expected) - apart;
        }

        var ratio = apart / (value + expected);
        var sum = apart * ratio;
        var term = 2 * value * ratio;
        for (var i = 3; i < 2000; i += 2)
        {
            term *= ratio * ratio;
            var next = sum + term / i;
            if (next == sum)
            {
                break;
            }

            sum = next;
        }

        return sum;
    }

    // Where something that only grows is what is wanted, by Newton's way and by halves where that leads out. It is given
    // how far off a number is and how fast that changes there.
    static double Solve(Func<double, (double Off, double Slope)> at, double start, double low, double high)
    {
        var value = Math.Clamp(start, low, high);
        for (var i = 0; i < 200; i++)
        {
            var (off, slope) = at(value);
            if (off == 0)
            {
                break;
            }

            if (off < 0)
            {
                low = value;
            }
            else
            {
                high = value;
            }

            var next = value - off / slope;
            if (!(next > low && next < high))
            {
                next = low + (high - low) / 2;
            }

            var isDone = Math.Abs(next - value) <= Math.Abs(next) * 3e-16;
            value = next;
            if (isDone)
            {
                break;
            }
        }

        return value;
    }
}
