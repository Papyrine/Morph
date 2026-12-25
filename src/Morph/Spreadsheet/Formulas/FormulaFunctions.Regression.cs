// CORREL, SLOPE and the rest of the numbers in pairs, LINEST with its relations, and the tests.
static partial class FormulaFunctions
{
    static void RegisterRegression(Action<FormulaFunction> add)
    {
        Pairs("CORREL", 0, (known, _) => Correlation(known));
        Pairs("PEARSON", 0, (known, _) => Correlation(known));
        Pairs("RSQ", 0, (known, _) => Correlation(known) is {IsError: false} found ? Number(found.Number * found.Number) : Error(FormulaError.DivideByZero));
        Pairs("COVAR", 0, (known, _) => Over(known.Products, known.Count));
        Pairs("COVARIANCE.P", 0, (known, _) => Over(known.Products, known.Count));
        Pairs("COVARIANCE.S", 0, (known, _) => Over(known.Products, Math.Max(0, known.Count - 1)));
        Pairs("SLOPE", 0, (known, _) => Over(known.Products, known.SecondSquares));
        Pairs("INTERCEPT", 0, (known, _) => Forecast(known, 0));
        Pairs("STEYX", 0, (known, _) => known.Count < 3 || known.SecondSquares == 0
            ? Error(FormulaError.DivideByZero)
            : Number(Math.Sqrt(Math.Max(0, known.FirstSquares - known.Products * known.Products / known.SecondSquares) / (known.Count - 2))));
        Pairs("FORECAST", 1, (known, args) => ForecastAt(known, args));
        Pairs("FORECAST.LINEAR", 1, (known, args) => ForecastAt(known, args));
        add(Placed(new("LINEST", 1, 4, _ => Regression(_, false))));
        add(Placed(new("LOGEST", 1, 4, _ => Regression(_, true))));
        add(Placed(new("TREND", 1, 4, _ => Trend(_, false))));
        add(Placed(new("GROWTH", 1, 4, _ => Trend(_, true))));
        add(Placed(new("PROB", 3, 4, Probability)));
        add(Several("STANDARDIZE", 3, _ => _[2] <= 0 ? double.NaN : (_[0] - _[1]) / _[2]));
        add(Several("FISHER", 1, _ => Math.Abs(_[0]) >= 1 ? double.NaN : Math.Atanh(_[0])));
        add(Several("FISHERINV", 1, _ => Math.Tanh(_[0])));
        add(Several("GAMMA", 1, _ => SpecialFunctions.Gamma(_[0])));
        add(Several("GAMMALN", 1, _ => _[0] <= 0 ? double.NaN : SpecialFunctions.LogGamma(_[0])));
        add(Several("GAMMALN.PRECISE", 1, _ => _[0] <= 0 ? double.NaN : SpecialFunctions.LogGamma(_[0])));
        add(Several("GAUSS", 1, _ => SpecialFunctions.Erf(_[0] / Math.Sqrt(2)) / 2));
        add(Several("PHI", 1, _ => Distributions.NormalDensity(_[0])));
        foreach (var name in (string[]) ["Z.TEST", "ZTEST"])
        {
            add(Placed(new(name, 2, 3, NormalTest)));
        }

        foreach (var name in (string[]) ["T.TEST", "TTEST"])
        {
            add(Placed(new(name, 4, 4, StudentTest)));
        }

        foreach (var name in (string[]) ["F.TEST", "FTEST"])
        {
            add(Placed(new(name, 2, 2, FisherTest)));
        }

        foreach (var name in (string[]) ["CHISQ.TEST", "CHITEST"])
        {
            add(Placed(new(name, 2, 2, SquareTest)));
        }

        void Pairs(string name, int first, Func<PairedMoments, FunctionArguments, FormulaValue> map) =>
            add(Placed(new(name, first + 2, first + 2, args => Moments(args, first, out var error) is { } known ? map(known, args) : error)));
    }

    // What there is to know of the numbers of two arguments in pairs, remembered for the next formula that asks for
    // those ranges.
    static PairedMoments? Moments(FunctionArguments args, int first, out FormulaValue error)
    {
        var failed = FormulaValue.Blank;
        var (one, other) = (args.Raw(first), args.Raw(first + 1));
        var known = one.IsReference && other.IsReference && args.Evaluator.Book.Settle(one.Area) && args.Evaluator.Book.Settle(other.Area)
            ? args.Evaluator.Book.Memory.Moments((one.Area, other.Area), Work)
            : Work();
        error = failed;
        return known;

        PairedMoments? Work()
        {
            if (Paired(args, first, first + 1, out failed) is not var (left, right))
            {
                return null;
            }

            return PairedMoments.Of(left, right);
        }
    }

    static FormulaValue Correlation(PairedMoments known) =>
        known.FirstSquares == 0 || known.SecondSquares == 0
            ? Error(FormulaError.DivideByZero)
            : Over(known.Products, Math.Sqrt(known.FirstSquares * known.SecondSquares));

    static FormulaValue Forecast(PairedMoments known, double at) =>
        known.Count == 0 || known.SecondSquares == 0
            ? Error(FormulaError.DivideByZero)
            : Number(known.FirstMean + known.Products / known.SecondSquares * (at - known.SecondMean));

    static FormulaValue ForecastAt(PairedMoments known, FunctionArguments args)
    {
        var at = args.Number(0);
        return at.IsError ? at : Forecast(known, at.Number);
    }

    // What a regression is given: the numbers wanted, the columns they are to be made of and which way those go.
    readonly record struct Fitted(double[] Wanted, double[][] Columns, bool ByRow, bool IsPlain);

    static Fitted? Fit(FunctionArguments args, bool logarithm, out FormulaValue error)
    {
        error = Error(FormulaError.Value);
        var wanted = args.Array(0);
        if (Grid(wanted) is not { } numbers)
        {
            return null;
        }

        var (rows, columns) = (wanted.GetLength(0), wanted.GetLength(1));
        var list = numbers.SelectMany(_ => _).ToArray();
        if (logarithm)
        {
            if (list.Any(_ => _ <= 0))
            {
                error = Error(FormulaError.Number);
                return null;
            }

            list = Array.ConvertAll(list, Math.Log);
        }

        if (args.IsMissing(1))
        {
            return new(list, [[.. Enumerable.Range(1, list.Length).Select(_ => (double) _)]], false, true);
        }

        var others = args.Array(1);
        if (Grid(others) is not { } known)
        {
            return null;
        }

        var (height, width) = (others.GetLength(0), others.GetLength(1));
        if (height == rows &&
            width == columns)
        {
            return new(list, [[.. known.SelectMany(_ => _)]], false, true);
        }

        if (columns == 1 &&
            height == rows)
        {
            return new(list, Turned(known), false, false);
        }

        if (rows == 1 &&
            width == columns)
        {
            return new(list, known, true, false);
        }

        if (height * width == list.Length)
        {
            return new(list, [[.. known.SelectMany(_ => _)]], false, true);
        }

        error = Error(FormulaError.Reference);
        return null;
    }

    // The numbers of an array by its rows, or null where there is anything else in it.
    static double[][]? Grid(FormulaValue[,] values)
    {
        var rows = new double[values.GetLength(0)][];
        for (var r = 0; r < rows.Length; r++)
        {
            rows[r] = new double[values.GetLength(1)];
            for (var c = 0; c < rows[r].Length; c++)
            {
                if (!values[r, c].IsNumber)
                {
                    return null;
                }

                rows[r][c] = values[r, c].Number;
            }
        }

        return rows;
    }

    static double[][] Turned(double[][] rows) =>
        [.. Enumerable.Range(0, rows[0].Length).Select(column => Array.ConvertAll(rows, _ => _[column]))];

    // Whether a number is added, which it is where that is left out.
    static FormulaValue Adds(FunctionArguments args, int index) =>
        args.IsMissing(index) ? FormulaValue.True : args.Boolean(index);

    static FormulaValue Regression(FunctionArguments args, bool logarithm)
    {
        if (Fit(args, logarithm, out var error) is not { } fitted)
        {
            return error;
        }

        var adds = Adds(args, 2);
        var tells = args.Boolean(3, false);
        if (adds.IsError ||
            tells.IsError)
        {
            return adds.IsError ? adds : tells;
        }

        var found = new LeastSquares(fitted.Wanted, fitted.Columns, adds.Boolean);
        var size = fitted.Columns.Length;
        var result = new FormulaValue[tells.Boolean ? 5 : 1, size + 1];

        // From the last column to the first.
        for (var c = 0; c < size; c++)
        {
            result[0, c] = Shown(found.Factors[size - 1 - c]);
        }

        result[0, size] = Shown(found.Added);
        if (!tells.Boolean)
        {
            return FormulaValue.FromArray(result);
        }

        for (var c = 0; c < size; c++)
        {
            result[1, c] = Number(found.Errors[size - 1 - c]);
        }

        result[1, size] = adds.Boolean ? Number(found.AddedError) : Error(FormulaError.NotAvailable);
        for (var r = 2; r < 5; r++)
        {
            for (var c = 2; c <= size; c++)
            {
                result[r, c] = Error(FormulaError.NotAvailable);
            }
        }

        var variance = found.Freedom > 0 ? found.Left / found.Freedom : 0;
        result[2, 0] = Over(found.Explained, found.Explained + found.Left);
        result[2, 1] = Number(Math.Sqrt(variance));
        result[3, 0] = found.Left == 0 ? Error(FormulaError.Number) : Number(found.Explained / found.Used / variance);
        result[3, 1] = Number(found.Freedom);
        result[4, 0] = Number(found.Explained);
        result[4, 1] = Number(found.Left);
        return FormulaValue.FromArray(result);

        FormulaValue Shown(double number) => Number(logarithm ? Math.Exp(number) : number);
    }

    static FormulaValue Trend(FunctionArguments args, bool logarithm)
    {
        if (Fit(args, logarithm, out var error) is not { } fitted)
        {
            return error;
        }

        var adds = Adds(args, 3);
        if (adds.IsError)
        {
            return adds;
        }

        // Where to find it: the columns it was found of where nothing else is said.
        var (rows, columns) = (0, 0);
        double[][] at;
        if (args.IsMissing(2))
        {
            var wanted = args.Array(0);
            (rows, columns) = (wanted.GetLength(0), wanted.GetLength(1));
            at = fitted.Columns;
        }
        else
        {
            var places = args.Array(2);
            if (Grid(places) is not { } numbers)
            {
                return Error(FormulaError.Value);
            }

            (rows, columns) = (places.GetLength(0), places.GetLength(1));
            if (fitted.IsPlain)
            {
                at = [[.. numbers.SelectMany(_ => _)]];
            }
            else
            {
                at = fitted.ByRow ? numbers : Turned(numbers);
                if (at.Length != fitted.Columns.Length)
                {
                    return Error(FormulaError.Reference);
                }

                (rows, columns) = fitted.ByRow ? (1, columns) : (rows, 1);
            }
        }

        var found = new LeastSquares(fitted.Wanted, fitted.Columns, adds.Boolean);
        var result = new FormulaValue[rows, columns];
        for (var place = 0; place < at[0].Length; place++)
        {
            var sum = found.Added;
            for (var column = 0; column < at.Length; column++)
            {
                sum += found.Factors[column] * at[column][place];
            }

            result[place / columns, place % columns] = Number(logarithm ? Math.Exp(sum) : sum);
        }

        return rows == 1 && columns == 1 ? result[0, 0] : FormulaValue.FromArray(result);
    }

    static FormulaValue Probability(FunctionArguments args)
    {
        if (Paired(args, 0, 1, out var error) is not var (values, parts))
        {
            return error;
        }

        var low = args.Number(2);
        var high = args.IsMissing(3) ? low : args.Number(3);
        if (low.IsError ||
            high.IsError)
        {
            return low.IsError ? low : high;
        }

        if (Math.Abs(parts.Sum() - 1) > 1e-7)
        {
            return Error(FormulaError.Number);
        }

        var sum = 0d;
        for (var i = 0; i < values.Count; i++)
        {
            if (values[i] >= low.Number &&
                values[i] <= high.Number)
            {
                sum += parts[i];
            }
        }

        return Number(sum);
    }

    // The numbers of an argument, or an error there is among them.
    static List<double>? Listed(FunctionArguments args, int index, out FormulaValue error)
    {
        var numbers = new List<double>();
        if (Numbers(args, index, numbers) is { } wrong)
        {
            error = Error(wrong);
            return null;
        }

        error = FormulaValue.Blank;
        return numbers;
    }

    static FormulaValue NormalTest(FunctionArguments args)
    {
        if (Listed(args, 0, out var error) is not { } numbers)
        {
            return error;
        }

        var mean = args.Number(1);
        var deviation = args.Count < 3 ? FormulaValue.Blank : args.IsMissing(2) ? Number(0) : args.Number(2);
        if (mean.IsError ||
            deviation.IsError)
        {
            return mean.IsError ? mean : deviation;
        }

        if (numbers.Count == 0)
        {
            return Error(FormulaError.NotAvailable);
        }

        if (deviation is {IsNumber: true, Number: <= 0})
        {
            return Error(FormulaError.Number);
        }

        var spread = Summarised(numbers, SampleDeviation, false);
        if (spread.IsError ||
            spread.Number == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        var size = deviation.IsNumber ? deviation.Number : spread.Number;
        return Number(Distributions.Normal((mean.Number - numbers.Sum() / numbers.Count) / (size / Math.Sqrt(numbers.Count))));
    }

    static FormulaValue StudentTest(FunctionArguments args)
    {
        var sides = args.Number(2);
        var kind = args.Number(3);
        if (sides.IsError ||
            kind.IsError)
        {
            return sides.IsError ? sides : kind;
        }

        var (tails, way) = (Math.Truncate(sides.Number), Math.Truncate(kind.Number));
        if (tails is not (1 or 2) ||
            way is not (1 or 2 or 3))
        {
            return Error(FormulaError.Number);
        }

        double value;
        double freedom;
        if (way == 1)
        {
            if (Paired(args, 0, 1, out var failed) is not var (left, right))
            {
                return failed;
            }

            var apart = left.Zip(right, (one, other) => one - other).ToArray();
            var spread = SampleVariance(apart);
            if (spread.IsError ||
                spread.Number == 0)
            {
                return Error(FormulaError.DivideByZero);
            }

            value = Mean(apart) / Math.Sqrt(spread.Number / apart.Length);
            freedom = apart.Length - 1;
        }
        else
        {
            if (Listed(args, 0, out var error) is not { } first ||
                Listed(args, 1, out error) is not { } second)
            {
                return error;
            }

            var (one, other) = (Summarised(first, SampleVariance, false), Summarised(second, SampleVariance, false));
            if (one.IsError ||
                other.IsError ||
                one.Number + other.Number == 0)
            {
                return Error(FormulaError.DivideByZero);
            }

            double share;
            if (way == 2)
            {
                freedom = first.Count + second.Count - 2;
                share = ((first.Count - 1) * one.Number + (second.Count - 1) * other.Number) / freedom * (1d / first.Count + 1d / second.Count);
            }
            else
            {
                var (firstShare, secondShare) = (one.Number / first.Count, other.Number / second.Count);
                share = firstShare + secondShare;
                freedom = share * share / (firstShare * firstShare / (first.Count - 1) + secondShare * secondShare / (second.Count - 1));
            }

            value = (first.Sum() / first.Count - second.Sum() / second.Count) / Math.Sqrt(share);
        }

        return Number(tails * Distributions.StudentAbove(Math.Abs(value), freedom));
    }

    static FormulaValue FisherTest(FunctionArguments args)
    {
        if (Listed(args, 0, out var error) is not { } first ||
            Listed(args, 1, out error) is not { } second)
        {
            return error;
        }

        var (one, other) = (Summarised(first, SampleVariance, false), Summarised(second, SampleVariance, false));
        if (one.IsError ||
            other.IsError ||
            one.Number == 0 ||
            other.Number == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        var ratio = one.Number / other.Number;
        return Number(2 * Math.Min(
            Distributions.Fisher(ratio, first.Count - 1, second.Count - 1, true),
            Distributions.Fisher(ratio, first.Count - 1, second.Count - 1, false)));
    }

    static FormulaValue SquareTest(FunctionArguments args)
    {
        if (Paired(args, 0, 1, out var error) is not var (found, expected))
        {
            return error;
        }

        var values = args.Array(0);
        var (rows, columns) = (values.GetLength(0), values.GetLength(1));
        if (rows * columns == 1)
        {
            return Error(FormulaError.NotAvailable);
        }

        if (found.Count == 0 ||
            expected.Contains(0))
        {
            return Error(FormulaError.DivideByZero);
        }

        var sum = 0d;
        for (var i = 0; i < found.Count; i++)
        {
            sum += (found[i] - expected[i]) * (found[i] - expected[i]) / expected[i];
        }

        var freedom = rows == 1 || columns == 1 ? rows * columns - 1 : (rows - 1) * (columns - 1);
        return sum < 0 ? Error(FormulaError.Number) : Number(SpecialFunctions.GammaPart(freedom / 2d, sum / 2, true));
    }
}
