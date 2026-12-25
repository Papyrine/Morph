// NORM.DIST, T.INV and the rest of the distributions, by their names of today and those they had before Excel 2010.
static partial class FormulaFunctions
{
    // Which place takes a logical, which mostly says whether the whole of a distribution up to a number is asked for.
    static readonly Dictionary<string, int> logicalPlaces = new()
    {
        ["NORM.S.DIST"] = 1,
        ["T.DIST"] = 2,
        ["CHISQ.DIST"] = 2,
        ["POISSON.DIST"] = 2,
        ["POISSON"] = 2,
        ["EXPON.DIST"] = 2,
        ["EXPONDIST"] = 2,
        ["NORM.DIST"] = 3,
        ["NORMDIST"] = 3,
        ["LOGNORM.DIST"] = 3,
        ["F.DIST"] = 3,
        ["BETA.DIST"] = 3,
        ["GAMMA.DIST"] = 3,
        ["GAMMADIST"] = 3,
        ["BINOM.DIST"] = 3,
        ["BINOMDIST"] = 3,
        ["NEGBINOM.DIST"] = 3,
        ["WEIBULL.DIST"] = 3,
        ["WEIBULL"] = 3,
        ["HYPGEOM.DIST"] = 4,
        ["ACCRINT"] = 7
    };

    // A logical as 1 or 0. A text is one where it says TRUE or FALSE, and not where it is a number.
    static FormulaValue Told(FunctionArguments args, int index)
    {
        var told = args.Boolean(index);
        return told.IsError ? told : Number(told.Boolean ? 1 : 0);
    }

    static void RegisterDistributions(Action<FormulaFunction> add)
    {
        Both("NORM.DIST", "NORMDIST", 4, NormalDistribution);
        Both("NORM.INV", "NORMINV", 3, _ => _[2] <= 0 ? double.NaN : _[1] + _[2] * Distributions.NormalAt(_[0]));
        add(Several("NORM.S.DIST", 2, _ => _[1] != 0 ? Distributions.Normal(_[0]) : Distributions.NormalDensity(_[0])));
        add(Several("NORMSDIST", 1, _ => Distributions.Normal(_[0])));
        Both("NORM.S.INV", "NORMSINV", 1, _ => Distributions.NormalAt(_[0]));
        add(Several("LOGNORM.DIST", 4, LogNormal));
        add(Several("LOGNORMDIST", 3, _ => LogNormal([.._, 1])));
        Both("LOGNORM.INV", "LOGINV", 3, _ => _[2] <= 0 ? double.NaN : Math.Exp(_[1] + _[2] * Distributions.NormalAt(_[0])));

        add(SeveralOf("T.DIST", 3, Student));
        add(Several("T.DIST.RT", 2, _ => _[1] < 1 ? double.NaN : Distributions.Student(-_[0], Math.Truncate(_[1]))));
        add(Several("T.DIST.2T", 2, _ => _[1] < 1 || _[0] < 0 ? double.NaN : 2 * Distributions.StudentAbove(_[0], Math.Truncate(_[1]))));
        add(Several("TDIST", 3, _ => _[1] < 1 || _[0] < 0 || Math.Truncate(_[2]) is not (1 or 2) ? double.NaN : Math.Truncate(_[2]) * Distributions.StudentAbove(_[0], Math.Truncate(_[1]))));
        add(SeveralOf("T.INV", 2, StudentInverse));
        add(SeveralOf("T.INV.2T", 2, StudentInverseOfBoth));
        add(SeveralOf("TINV", 2, StudentInverseOfBoth));

        add(Several("CHISQ.DIST", 3, _ => IsFreedom(_[1]) ? GammaDistribution(_[0], Math.Truncate(_[1]) / 2, 2, _[2] != 0) : double.NaN));
        Both("CHISQ.DIST.RT", "CHIDIST", 2, _ => _[0] < 0 || !IsFreedom(_[1]) ? double.NaN : SpecialFunctions.GammaPart(Math.Truncate(_[1]) / 2, _[0] / 2, true));
        add(Several("CHISQ.INV", 2, _ => IsFreedom(_[1]) ? 2 * Distributions.GammaAt(Math.Truncate(_[1]) / 2, _[0], 1 - _[0]) : double.NaN));
        Both("CHISQ.INV.RT", "CHIINV", 2, _ => IsFreedom(_[1]) ? 2 * Distributions.GammaAt(Math.Truncate(_[1]) / 2, 1 - _[0], _[0]) : double.NaN);

        add(Several("F.DIST", 4, _ => !IsFisher(_) ? double.NaN :
            _[3] != 0 ? Distributions.Fisher(_[0], Math.Truncate(_[1]), Math.Truncate(_[2]), false) :
            Distributions.FisherDensity(_[0], Math.Truncate(_[1]), Math.Truncate(_[2]))));
        Both("F.DIST.RT", "FDIST", 3, _ => IsFisher(_) ? Distributions.Fisher(_[0], Math.Truncate(_[1]), Math.Truncate(_[2]), true) : double.NaN);
        add(Several("F.INV", 3, _ => IsFisher(_) ? Distributions.FisherAt(Math.Truncate(_[1]), Math.Truncate(_[2]), _[0], 1 - _[0]) : double.NaN));
        Both("F.INV.RT", "FINV", 3, _ => IsFisher(_) ? Distributions.FisherAt(Math.Truncate(_[1]), Math.Truncate(_[2]), 1 - _[0], _[0]) : double.NaN);

        add(Several("BETA.DIST", 4, _ => BetaDistribution(_[0], _[1], _[2], _[3] != 0, _[4], _[5]), 0, 1));
        add(Several("BETADIST", 3, _ => BetaDistribution(_[0], _[1], _[2], true, _[3], _[4]), 0, 1));
        Both("BETA.INV", "BETAINV", 3, BetaInverse, 0, 1);

        Both("GAMMA.DIST", "GAMMADIST", 4, _ => _[1] <= 0 || _[2] <= 0 || (_[0] == 0 && _[1] == 1 && _[3] == 0) ? double.NaN : GammaDistribution(_[0], _[1], _[2], _[3] != 0));
        Both("GAMMA.INV", "GAMMAINV", 3, _ => _[1] <= 0 || _[2] <= 0 ? double.NaN : _[2] * Distributions.GammaAt(_[1], _[0], 1 - _[0]));

        Both("BINOM.DIST", "BINOMDIST", 4, _ => BinomialDistribution(Math.Truncate(_[0]), Math.Truncate(_[1]), _[2], _[3] != 0));
        add(Several("BINOM.DIST.RANGE", 3, BinomialRange, double.NaN));
        Both("BINOM.INV", "CRITBINOM", 3, BinomialInverse);
        add(Several("NEGBINOM.DIST", 4, NegativeBinomial));
        add(Several("NEGBINOMDIST", 3, _ => NegativeBinomial([.._, 0])));
        add(Several("HYPGEOM.DIST", 5, Hypergeometric));
        add(Several("HYPGEOMDIST", 4, _ => Hypergeometric([.._, 0])));

        Both("POISSON.DIST", "POISSON", 3, PoissonDistribution);
        Both("EXPON.DIST", "EXPONDIST", 3, _ => _[0] < 0 || _[1] <= 0 ? double.NaN :
            _[2] != 0 ? -double.ExpM1(-_[0] * _[1]) : _[1] * Math.Exp(-_[0] * _[1]));
        Both("WEIBULL.DIST", "WEIBULL", 4, Weibull);

        Both("CONFIDENCE.NORM", "CONFIDENCE", 3, _ => IsConfidence(_) ? -Distributions.NormalAt(_[0] / 2) * _[1] / Math.Sqrt(Math.Truncate(_[2])) : double.NaN);
        add(SeveralOf("CONFIDENCE.T", 3, _ => !IsConfidence(_) ? Error(FormulaError.Number) :
            Math.Truncate(_[2]) is var size && size == 1 ? Error(FormulaError.DivideByZero) :
            Number(Distributions.StudentAt(_[0], size - 1) * _[1] / Math.Sqrt(size))));

        void Both(string name, string before, int least, Func<double[], double> map, params double[] others)
        {
            add(Several(name, least, map, others));
            add(Several(before, least, map, others));
        }
    }

    static double NormalDistribution(double[] numbers)
    {
        var (value, mean, deviation) = (numbers[0], numbers[1], numbers[2]);
        return deviation <= 0 ? double.NaN :
            numbers[3] != 0 ? Distributions.Normal((value - mean) / deviation) :
            Distributions.NormalDensity((value - mean) / deviation) / deviation;
    }

    static double LogNormal(double[] numbers)
    {
        var (value, mean, deviation) = (numbers[0], numbers[1], numbers[2]);
        if (value <= 0 ||
            deviation <= 0)
        {
            return double.NaN;
        }

        var place = (Math.Log(value) - mean) / deviation;
        return numbers[3] != 0 ? Distributions.Normal(place) : Distributions.NormalDensity(place) / (value * deviation);
    }

    static FormulaValue Student(double[] numbers)
    {
        var (value, freedom) = (numbers[0], Math.Truncate(numbers[1]));
        if (freedom < 1)
        {
            return Error(numbers[2] != 0 || (freedom < 0 && value * value != -freedom) ? FormulaError.Number : FormulaError.DivideByZero);
        }

        return Number(numbers[2] != 0 ? Distributions.Student(value, freedom) : Distributions.StudentDensity(value, freedom));
    }

    static FormulaValue StudentInverse(double[] numbers)
    {
        var (below, freedom) = (numbers[0], Math.Truncate(numbers[1]));
        if (below == 0 &&
            freedom == 1)
        {
            return Error(FormulaError.DivideByZero);
        }

        return Number(below > 0.5 ? Distributions.StudentAt(2 * (1 - below), freedom) : -Distributions.StudentAt(2 * below, freedom));
    }

    // Of more than 1 it is the number below 0 that half of it is above.
    static FormulaValue StudentInverseOfBoth(double[] numbers)
    {
        var (outside, freedom) = (numbers[0], Math.Truncate(numbers[1]));
        if (outside == 0 &&
            freedom == 1)
        {
            return Error(FormulaError.DivideByZero);
        }

        return Number(outside is > 1 and < 2 ? -Distributions.StudentAt(2 - outside, freedom) : Distributions.StudentAt(outside, freedom));
    }

    static bool IsFreedom(double freedom) =>
        freedom >= 1 && Math.Truncate(freedom) <= 1e10;

    static bool IsFisher(double[] numbers) =>
        numbers[0] >= 0 && IsFreedom(numbers[1]) && IsFreedom(numbers[2]);

    static bool IsConfidence(double[] numbers) =>
        numbers[0] is > 0 and < 1 && numbers[1] > 0 && numbers[2] >= 1;

    static double GammaDistribution(double value, double shape, double scale, bool isPart) =>
        value < 0 ? double.NaN :
        isPart ? SpecialFunctions.GammaPart(shape, value / scale, false) :
        Distributions.GammaDensity(value, shape, scale);

    static double BetaDistribution(double value, double first, double second, bool isPart, double low, double high)
    {
        if (first <= 0 ||
            second <= 0 ||
            value < low ||
            value > high ||
            low >= high)
        {
            return double.NaN;
        }

        var part = (value - low) / (high - low);
        return isPart
            ? SpecialFunctions.BetaPart(first, second, part, (high - value) / (high - low))
            : Distributions.BetaDensity(part, first, second) / (high - low);
    }

    static double BetaInverse(double[] numbers)
    {
        var (below, low, high) = (numbers[0], numbers[3], numbers[4]);
        return numbers[1] <= 0 || numbers[2] <= 0 || low >= high || below is not (> 0 and < 1)
            ? double.NaN
            : low + Distributions.BetaAt(numbers[1], numbers[2], below, 1 - below).Value * (high - low);
    }

    static double BinomialDistribution(double count, double tries, double part, bool isPart)
    {
        if (count < 0 ||
            count > tries ||
            part is < 0 or > 1 ||
            (!isPart && part == 1 && count == 0 && tries > 0))
        {
            return double.NaN;
        }

        return isPart ? BinomialBelow(count, tries, part) : Distributions.Binomial(count, tries, part, 1 - part);
    }

    static double BinomialBelow(double count, double tries, double part) =>
        count < 0 ? 0 :
        count >= tries ? 1 :
        SpecialFunctions.BetaPart(tries - count, count + 1, 1 - part, part);

    static double BinomialRange(double[] numbers)
    {
        var (tries, part, from) = (Math.Truncate(numbers[0]), numbers[1], Math.Truncate(numbers[2]));
        var to = double.IsNaN(numbers[3]) ? from : Math.Truncate(numbers[3]);
        if (from < 0 ||
            from > to ||
            to > tries ||
            part is < 0 or > 1)
        {
            return double.NaN;
        }

        return from == to
            ? Distributions.Binomial(from, tries, part, 1 - part)
            : BinomialBelow(to, tries, part) - BinomialBelow(from - 1, tries, part);
    }

    // The least count that at least so much of the distribution is no more than.
    static double BinomialInverse(double[] numbers)
    {
        var (tries, part, below) = (Math.Truncate(numbers[0]), numbers[1], numbers[2]);
        if (tries < 0 ||
            part is not (> 0 and < 1) ||
            below is not (> 0 and < 1))
        {
            return double.NaN;
        }

        var (low, high) = (0d, tries);
        while (low < high)
        {
            var middle = Math.Floor((low + high) / 2);
            if (BinomialBelow(middle, tries, part) >= below)
            {
                high = middle;
            }
            else
            {
                low = middle + 1;
            }
        }

        return low;
    }

    static double NegativeBinomial(double[] numbers)
    {
        var (failures, wanted, part) = (Math.Truncate(numbers[0]), Math.Truncate(numbers[1]), numbers[2]);
        if (failures < 0 ||
            wanted < 1 ||
            part is not (> 0 and < 1))
        {
            return double.NaN;
        }

        return numbers[3] != 0
            ? SpecialFunctions.BetaPart(wanted, failures + 1, part, 1 - part)
            : wanted / (wanted + failures) * Distributions.Binomial(wanted, wanted + failures, part, 1 - part);
    }

    static double Hypergeometric(double[] numbers)
    {
        var (count, sample, marked, all) = (Math.Truncate(numbers[0]), Math.Truncate(numbers[1]), Math.Truncate(numbers[2]), Math.Truncate(numbers[3]));
        if (count < 0 ||
            sample < 0 ||
            sample > all ||
            marked < 0 ||
            marked > all)
        {
            return double.NaN;
        }

        var least = Math.Max(0, sample + marked - all);
        var most = Math.Min(sample, marked);
        if (numbers[4] == 0)
        {
            return count < least || count > most ? 0 : Likely(count);
        }

        if (count >= most ||
            count < least)
        {
            return count < least ? 0 : 1;
        }

        // Each from the one after it.
        var term = Likely(count);
        var sum = term;
        for (var i = count; i > least; i--)
        {
            term *= i * (all - marked - sample + i) / ((marked - i + 1) * (sample - i + 1));
            sum += term;
        }

        return sum;

        double Likely(double value)
        {
            var part = sample / all;
            var rest = 1 - part;
            return Distributions.Binomial(value, marked, part, rest) *
                   Distributions.Binomial(sample - value, all - marked, part, rest) /
                   Distributions.Binomial(sample, all, part, rest);
        }
    }

    static double PoissonDistribution(double[] numbers)
    {
        var (count, expected) = (Math.Truncate(numbers[0]), numbers[1]);

        // Of 0 Excel works it out whatever is expected.
        return count < 0 || (expected < 0 && count > 0) ? double.NaN :
            numbers[2] != 0 && count > 0 ? SpecialFunctions.GammaPart(count + 1, expected, true) :
            Distributions.Poisson(count, expected);
    }

    static double Weibull(double[] numbers)
    {
        var (value, shape, scale) = (numbers[0], numbers[1], numbers[2]);
        if (value < 0 ||
            shape <= 0 ||
            scale <= 0)
        {
            return double.NaN;
        }

        var raised = Math.Pow(value / scale, shape);
        return numbers[3] != 0 ? -double.ExpM1(-raised) :
            value == 0 ? 0 :
            shape / value * raised * Math.Exp(-raised);
    }
}
