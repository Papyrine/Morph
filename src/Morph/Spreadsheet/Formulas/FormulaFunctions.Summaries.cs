// AVEDEV, KURT, PERCENTILE, QUARTILE and the other summaries of some numbers, and those that count a logical and a text too.
static partial class FormulaFunctions
{
    static void RegisterSummaries(Action<FormulaFunction> add)
    {
        add(new("AVEDEV", 1, 255, _ => Summary(_, AverageDeviation)));
        add(new("DEVSQ", 1, 255, _ => Summary(_, SquaredDeviations)));
        add(new("GEOMEAN", 1, 255, _ => Summary(_, GeometricMean)));
        add(new("HARMEAN", 1, 255, _ => Summary(_, HarmonicMean)));
        add(new("KURT", 1, 255, _ => Summary(_, Kurtosis)));
        add(new("SKEW", 1, 255, _ => Summary(_, numbers => Skewness(numbers, true))));
        add(new("SKEW.P", 1, 255, _ => Summary(_, numbers => Skewness(numbers, false))));
        add(new("AVERAGEA", 1, 255, _ => OfAll(_, true, numbers => numbers.Length == 0 ? Error(FormulaError.DivideByZero) : Number(Mean(numbers)))));
        add(new("MAXA", 1, 255, _ => OfAll(_, false, numbers => Number(numbers.Length == 0 ? 0 : Largest(numbers)))));
        add(new("MINA", 1, 255, _ => OfAll(_, false, numbers => Number(numbers.Length == 0 ? 0 : Smallest(numbers)))));
        add(new("STDEVA", 1, 255, _ => OfAll(_, false, SampleDeviation)));
        add(new("STDEVPA", 1, 255, _ => OfAll(_, false, PopulationDeviation)));
        add(new("VARA", 1, 255, _ => OfAll(_, false, SampleVariance)));
        add(new("VARPA", 1, 255, _ => OfAll(_, false, PopulationVariance)));
        add(Taking(new("MODE.MULT", 1, 255, Modes), ArgumentKind.Array));
        foreach (var (name, exclusive) in ((string, bool)[]) [("PERCENTILE", false), ("PERCENTILE.INC", false), ("PERCENTILE.EXC", true)])
        {
            add(Placed(new(name, 2, 2, _ => OfPart(_, (sorted, part) => Percentile(sorted, part, exclusive)))));
        }

        foreach (var (name, exclusive) in ((string, bool)[]) [("QUARTILE", false), ("QUARTILE.INC", false), ("QUARTILE.EXC", true)])
        {
            add(Placed(new(name, 2, 2, _ => OfPart(_, (sorted, quarter) => Quartile(sorted, quarter, exclusive)))));
        }

        foreach (var (name, exclusive) in ((string, bool)[]) [("PERCENTRANK", false), ("PERCENTRANK.INC", false), ("PERCENTRANK.EXC", true)])
        {
            add(Placed(new(name, 2, 3, _ => PercentRank(_, exclusive))));
        }

        add(Placed(new("TRIMMEAN", 2, 2, _ => OfPart(_, TrimmedMean))));
    }

    static double Mean(ReadOnlySpan<double> numbers)
    {
        var total = 0d;
        foreach (var number in numbers)
        {
            total += number;
        }

        return total / numbers.Length;
    }

    static double Largest(ReadOnlySpan<double> numbers)
    {
        var largest = numbers[0];
        foreach (var number in numbers)
        {
            largest = Math.Max(largest, number);
        }

        return largest;
    }

    static double Smallest(ReadOnlySpan<double> numbers)
    {
        var smallest = numbers[0];
        foreach (var number in numbers)
        {
            smallest = Math.Min(smallest, number);
        }

        return smallest;
    }

    static FormulaValue AverageDeviation(ReadOnlySpan<double> numbers)
    {
        if (numbers.Length == 0)
        {
            return Error(FormulaError.Number);
        }

        var mean = Mean(numbers);
        var sum = 0d;
        foreach (var number in numbers)
        {
            sum += Math.Abs(number - mean);
        }

        return Number(sum / numbers.Length);
    }

    static FormulaValue SquaredDeviations(ReadOnlySpan<double> numbers) =>
        numbers.Length == 0 ? Error(FormulaError.Number) : Number(Deviations(numbers, Mean(numbers), 2));

    // How far the numbers are from their mean, each to a power, added up.
    static double Deviations(ReadOnlySpan<double> numbers, double mean, int power)
    {
        var sum = 0d;
        foreach (var number in numbers)
        {
            var apart = number - mean;
            var square = apart * apart;
            sum += power switch
            {
                2 => square,
                3 => square * apart,
                _ => square * square
            };
        }

        return sum;
    }

    static FormulaValue GeometricMean(ReadOnlySpan<double> numbers)
    {
        var sum = 0d;
        foreach (var number in numbers)
        {
            if (number <= 0)
            {
                return Error(FormulaError.Number);
            }

            sum += Math.Log(number);
        }

        return numbers.Length == 0 ? Error(FormulaError.Number) : Number(Math.Exp(sum / numbers.Length));
    }

    static FormulaValue HarmonicMean(ReadOnlySpan<double> numbers)
    {
        var sum = 0d;
        foreach (var number in numbers)
        {
            if (number <= 0)
            {
                return Error(FormulaError.Number);
            }

            sum += 1 / number;
        }

        return numbers.Length == 0 ? Error(FormulaError.NotAvailable) : Number(numbers.Length / sum);
    }

    static FormulaValue Kurtosis(ReadOnlySpan<double> numbers)
    {
        double count = numbers.Length;
        var mean = Mean(numbers);
        var square = Deviations(numbers, mean, 2);
        if (count < 4 ||
            square == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        var variance = square / (count - 1);
        return Number(
            count * (count + 1) / ((count - 1) * (count - 2) * (count - 3)) * (Deviations(numbers, mean, 4) / (variance * variance)) -
            3 * (count - 1) * (count - 1) / ((count - 2) * (count - 3)));
    }

    static FormulaValue Skewness(ReadOnlySpan<double> numbers, bool isSample)
    {
        double count = numbers.Length;
        var mean = Mean(numbers);
        var square = Deviations(numbers, mean, 2);
        if (count < 3 ||
            square == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        var deviation = Math.Sqrt(square / (isSample ? count - 1 : count));
        var sum = Deviations(numbers, mean, 3) / (deviation * deviation * deviation);
        return Number(isSample ? count / ((count - 1) * (count - 2)) * sum : sum / count);
    }

    // What a function makes of numbers with the logicals and the texts of ranges among them, as 1, 0 and 0. Of an array
    // the numbers count alone, but that a text is 0 where AVERAGEA asks.
    static FormulaValue OfAll(FunctionArguments args, bool withText, Summarise summarise)
    {
        var numbers = args.Evaluator.Book.Memory.Rent();
        try
        {
            for (var index = 0; index < args.Count; index++)
            {
                var raw = args.IsMissing(index) ? Number(0) : args.Whole(index);
                if (!raw.IsReference &&
                    !raw.IsArray)
                {
                    var number = FormulaCoercion.ToNumber(raw, args.DateReading);
                    if (number.IsError)
                    {
                        return number;
                    }

                    numbers.Add(number.Number);
                    continue;
                }

                foreach (var value in raw.IsReference ? args.Evaluator.Cells(raw.Area).Select(_ => _.Value) : Flat(raw.Array))
                {
                    if (value.IsError)
                    {
                        return value;
                    }

                    if (value.IsNumber)
                    {
                        numbers.Add(value.Number);
                    }
                    else if (raw.IsReference ? !value.IsBlank : withText && value.IsText)
                    {
                        numbers.Add(value is {IsBoolean: true, Boolean: true} ? 1 : 0);
                    }
                }
            }

            return Summarised(numbers, summarise, false);
        }
        finally
        {
            args.Evaluator.Book.Memory.Return(numbers);
        }
    }

    // The numbers there are most of, in the order they come in, one below another.
    static FormulaValue Modes(FunctionArguments args)
    {
        var numbers = new List<double>();
        for (var index = 0; index < args.Count; index++)
        {
            if (args.IsMissing(index))
            {
                return Error(FormulaError.Value);
            }

            foreach (var value in args.Array(index))
            {
                if (value.IsError)
                {
                    return value;
                }

                if (value.IsNumber)
                {
                    numbers.Add(value.Number);
                }
            }
        }

        var counts = new Dictionary<double, int>();
        foreach (var number in numbers)
        {
            counts[number] = counts.GetValueOrDefault(number) + 1;
        }

        var most = counts.Count == 0 ? 0 : counts.Values.Max();
        if (most < 2)
        {
            return Error(FormulaError.NotAvailable);
        }

        var modes = numbers.Distinct().Where(_ => counts[_] == most).ToList();
        var result = new FormulaValue[modes.Count, 1];
        for (var i = 0; i < modes.Count; i++)
        {
            result[i, 0] = Number(modes[i]);
        }

        return modes.Count == 1 ? result[0, 0] : FormulaValue.FromArray(result);
    }

    delegate FormulaValue OfNumbersBySize(NumbersBySize sorted);

    delegate FormulaValue OfNumbersAndPart(NumbersBySize sorted, double part);

    // What a function makes of the numbers of its first argument in order of size and the number that its second is.
    static FormulaValue OfPart(FunctionArguments args, OfNumbersAndPart map)
    {
        // Worked out first: it can be a formula that asks for the numbers in order of size itself.
        var part = args.Number(1);
        return BySize(args, sorted => part.IsError ? part : map(sorted, part.Number));
    }

    static FormulaValue BySize(FunctionArguments args, OfNumbersBySize map)
    {
        var evaluator = args.Evaluator;
        if (PickedValues.Read(evaluator, args.Node(0))?.Numbers() is { } picked)
        {
            return picked.Error is { } first ? Error(first) : map(new(picked.Sorted));
        }

        var numbers = evaluator.Book.Memory.Rent();
        try
        {
            if (TryArray(args, numbers))
            {
                numbers.Sort();
                return map(new(numbers));
            }

            if (args.Raw(0) is {IsReference: true, Area: var area})
            {
                if (evaluator.Run(area) is { } run)
                {
                    var tally = evaluator.Tally(run, area.LastRow);
                    return tally.Error is { } failed ? Error(failed) : map(new(run.Sorted(tally.Numbers)));
                }

                if (evaluator.Sized(area) is var (sized, within, wrong))
                {
                    return wrong is { } known ? Error(known) : map(new(sized, within));
                }
            }

            if (Numbers(args, 0, numbers) is { } error)
            {
                return Error(error);
            }

            numbers.Sort();
            return map(new(numbers));
        }
        finally
        {
            evaluator.Book.Memory.Return(numbers);
        }
    }

    // How much of the numbers one of them is above, or a number between two of them, cut off after so many digits.
    static FormulaValue PercentRank(FunctionArguments args, bool exclusive)
    {
        var number = args.Number(1);
        if (number.IsError)
        {
            return number;
        }

        var digits = args.IsMissing(2) ? Number(3) : args.Number(2);
        if (digits.IsError ||
            digits.Number < 1)
        {
            return digits.IsError ? digits : Error(FormulaError.Number);
        }

        return BySize(args, sorted =>
        {
            var (value, count) = (number.Number, sorted.Count);
            var below = sorted.Below(value);
            if (below == count ||
                (below == 0 && sorted.At(0) != value))
            {
                return Error(FormulaError.NotAvailable);
            }

            var place = sorted.At(below) == value
                ? below
                : below - 1 + (value - sorted.At(below - 1)) / (sorted.At(below) - sorted.At(below - 1));
            var rank = count == 1 ? 1 : exclusive ? (place + 1) / (count + 1) : place / (count - 1);
            return Number(CutOff(rank, (int) Math.Min(Math.Truncate(digits.Number), 15)));
        });
    }

    // So many decimals of a number from 0 to 1, the rest cut off and not rounded. What is a hair below one more, by the
    // way it was worked out, is that.
    static double CutOff(double value, int digits)
    {
        var scale = Math.Pow(10, digits);
        return digits == 15 ? Math.Round(value, 15) : Math.Floor(Math.Round(value * scale, 15 - digits)) / scale;
    }

    // The mean without so much of the numbers, half from either end.
    static FormulaValue TrimmedMean(NumbersBySize sorted, double part)
    {
        if (part is not (>= 0 and < 1) ||
            sorted.Count == 0)
        {
            return Error(FormulaError.Number);
        }

        var cut = (int) Math.Floor(sorted.Count * part / 2);
        var sum = 0d;
        for (var i = cut; i < sorted.Count - cut; i++)
        {
            sum += sorted.At(i);
        }

        return Number(sum / (sorted.Count - 2 * cut));
    }
}
