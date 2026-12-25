using System.Runtime.InteropServices;

static partial class FormulaFunctions
{
    static void RegisterStatistics(Action<FormulaFunction> add)
    {
        add(new("AVERAGE", 1, 255, Average));
        add(new("MIN", 1, 255, _ => Extreme(_, false)));
        add(new("MAX", 1, 255, _ => Extreme(_, true)));
        add(new("COUNT", 1, 255, Count));
        add(new("COUNTA", 1, 255, CountA));
        add(Taking(new("COUNTBLANK", 1, 1, CountBlank), ArgumentKind.Cells));
        add(Taking(new("COUNTIF", 2, 2, CountIf), ArgumentKind.Cells, ArgumentKind.Each));
        add(TakingPairs(new("COUNTIFS", 2, 254, _ => Conditional(_, 0, ConditionalKind.Count)), 0));
        add(Taking(new("SUMIF", 2, 3, SumIf), ArgumentKind.Cells, ArgumentKind.Each, ArgumentKind.Cells));
        add(TakingPairs(new("SUMIFS", 3, 255, _ => Conditional(_, 1, ConditionalKind.Sum)), 1));
        add(Taking(new("AVERAGEIF", 2, 3, AverageIf), ArgumentKind.Cells, ArgumentKind.Each, ArgumentKind.Cells));
        add(TakingPairs(new("AVERAGEIFS", 3, 255, _ => Conditional(_, 1, ConditionalKind.Average)), 1));
        add(TakingPairs(new("MINIFS", 3, 255, _ => Conditional(_, 1, ConditionalKind.Min)), 1));
        add(TakingPairs(new("MAXIFS", 3, 255, _ => Conditional(_, 1, ConditionalKind.Max)), 1));
        add(new("MEDIAN", 1, 255, Median));
        add(Taking(new("MODE", 1, 255, Mode), ArgumentKind.Array));
        add(Taking(new("MODE.SNGL", 1, 255, Mode), ArgumentKind.Array));
        add(new("STDEV", 1, 255, _ => Summary(_, SampleDeviation)));
        add(new("STDEV.S", 1, 255, _ => Summary(_, SampleDeviation)));
        add(new("STDEVP", 1, 255, _ => Summary(_, PopulationDeviation)));
        add(new("STDEV.P", 1, 255, _ => Summary(_, PopulationDeviation)));
        add(new("VAR", 1, 255, _ => Summary(_, SampleVariance)));
        add(new("VAR.S", 1, 255, _ => Summary(_, SampleVariance)));
        add(new("VARP", 1, 255, _ => Summary(_, PopulationVariance)));
        add(new("VAR.P", 1, 255, _ => Summary(_, PopulationVariance)));
        add(Taking(new("LARGE", 2, 2, _ => Kth(_, true)), ArgumentKind.Whole, ArgumentKind.Each));
        add(Taking(new("SMALL", 2, 2, _ => Kth(_, false)), ArgumentKind.Whole, ArgumentKind.Each));
        add(Taking(new("RANK", 2, 3, _ => Rank(_, false)), ArgumentKind.Each, ArgumentKind.Cells, ArgumentKind.Each));
        add(Taking(new("RANK.EQ", 2, 3, _ => Rank(_, false)), ArgumentKind.Each, ArgumentKind.Cells, ArgumentKind.Each));
        add(Taking(new("RANK.AVG", 2, 3, _ => Rank(_, true)), ArgumentKind.Each, ArgumentKind.Cells, ArgumentKind.Each));
        add(Taking(new("SUBTOTAL", 2, 255, Subtotal), ArgumentKind.Each, ArgumentKind.Cells));
        add(Taking(new("SUMPRODUCT", 1, 255, SumProduct), ArgumentKind.Array));
    }

    static FormulaValue Average(FunctionArguments args)
    {
        var tally = Tally(args, RangePart.Sum, ConditionalKind.Average);
        if (tally.Error is { } error)
        {
            return Error(error);
        }

        return Average(tally);
    }

    static FormulaValue Average(RangeTally tally)
    {
        if (tally.Numbers == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        return Number(tally.Total / tally.Numbers);
    }

    static FormulaValue Extreme(FunctionArguments args, bool largest)
    {
        var tally = Tally(args, RangePart.Counts, largest ? ConditionalKind.Max : ConditionalKind.Min);
        if (tally.Error is { } error)
        {
            return Error(error);
        }

        return Number(largest ? tally.Most : tally.Least);
    }

    // COUNT counts the numbers in ranges; typed in, it counts the logicals and the text that reads as a
    // number too, and never fails.
    static FormulaValue Count(FunctionArguments args)
    {
        if (ArrayTally(args, ConditionalKind.Count) is { } known)
        {
            return Number(known.Numbers);
        }

        var count = 0;
        for (var index = 0; index < args.Count; index++)
        {
            if (args.IsMissing(index))
            {
                count++;
                continue;
            }

            var raw = args.Whole(index);
            if (raw.IsReference)
            {
                count += args.Evaluator.Tally(raw.Area, RangePart.Counts).Numbers;
                continue;
            }

            if (raw.IsArray)
            {
                foreach (var value in raw.Array)
                {
                    if (value.IsNumber)
                    {
                        count++;
                    }
                }

                continue;
            }

            if (raw.IsNumber ||
                raw.IsBoolean ||
                (raw.IsText && FormulaCoercion.ParseNumber(raw.Text, args.DateSystem) != null))
            {
                count++;
            }
        }

        return Number(count);
    }

    // Every value that is not blank, an empty text a formula made included.
    static FormulaValue CountA(FunctionArguments args)
    {
        var count = 0;
        for (var index = 0; index < args.Count; index++)
        {
            var raw = args.Raw(index);
            if (raw.IsReference)
            {
                count += args.Evaluator.Tally(raw.Area, RangePart.Counts).Filled;
                continue;
            }

            // A blank cell that a SORT or the like has put in an array is one of its values.
            if (raw.IsArray)
            {
                count += raw.Array.Length;
                continue;
            }

            // An argument typed in counts whatever it is, a left-out one included.
            count++;
        }

        return Number(count);
    }

    static FormulaValue CountBlank(FunctionArguments args)
    {
        if (args.Area(0) is not { } area)
        {
            return Error(FormulaError.Value);
        }

        return Number((double) area.Rows * area.Columns - args.Evaluator.Tally(area, RangePart.Counts).Written);
    }

    static FormulaValue Median(FunctionArguments args)
    {
        if (Only(args) is not { } range ||
            args.Evaluator.Sized(range) is not var (numbers, within, error))
        {
            return Summary(args, Median, true);
        }

        if (error is { } first)
        {
            return Error(first);
        }

        var (count, middle) = (within.To - within.From, (within.To - within.From) / 2);
        return count == 0
            ? Error(FormulaError.Number)
            : Median(count % 2 == 1 ? null : numbers.At(within, middle - 1), numbers.At(within, middle));
    }

    // Of numbers in order of size.
    static FormulaValue Median(ReadOnlySpan<double> sorted)
    {
        if (sorted.Length == 0)
        {
            return Error(FormulaError.Number);
        }

        var middle = sorted.Length / 2;
        return Median(sorted.Length % 2 == 1 ? null : sorted[middle - 1], sorted[middle]);
    }

    // The middle one, or what is halfway between the two there are.
    static FormulaValue Median(double? before, double middle) =>
        Number(before is { } other ? (other + middle) / 2 : middle);

    static FormulaValue Mode(FunctionArguments args)
    {
        var evaluator = args.Evaluator;
        if (Only(args) is not { } range)
        {
            // Unlike the others it takes no place left empty.
            return Enumerable.Range(0, args.Count).Any(args.IsMissing) ? Error(FormulaError.Value) : Summary(args, Mode);
        }

        double? commonest;
        FormulaError? error;
        if (evaluator.Run(range) is { } run)
        {
            var tally = evaluator.Tally(run, range.LastRow);
            error = tally.Error;
            commonest = error == null ? run.Commonest(tally.Numbers) : null;
        }
        else if (evaluator.Sized(range) is var (numbers, within, first))
        {
            error = first;
            commonest = error == null ? numbers.Commonest(within) : null;
        }
        else
        {
            return Summary(args, Mode);
        }

        return error is { } wrong ? Error(wrong) : commonest is { } number ? Number(number) : Error(FormulaError.NotAvailable);
    }

    // The value that comes most often, the first to come so often if several do; #N/A if none repeats.
    static FormulaValue Mode(ReadOnlySpan<double> numbers)
    {
        var best = double.NaN;
        var most = 1;
        var counts = new Dictionary<double, int>();
        foreach (var number in numbers)
        {
            var count = counts.GetValueOrDefault(number) + 1;
            counts[number] = count;
            if (count > most)
            {
                most = count;
                best = number;
            }
        }

        if (double.IsNaN(best))
        {
            return Error(FormulaError.NotAvailable);
        }

        return Number(best);
    }

    static FormulaValue SampleVariance(ReadOnlySpan<double> numbers) =>
        Variance(numbers, 1, false);

    static FormulaValue PopulationVariance(ReadOnlySpan<double> numbers) =>
        Variance(numbers, 0, false);

    static FormulaValue SampleDeviation(ReadOnlySpan<double> numbers) =>
        Variance(numbers, 1, true);

    static FormulaValue PopulationDeviation(ReadOnlySpan<double> numbers) =>
        Variance(numbers, 0, true);

    static FormulaValue Variance(ReadOnlySpan<double> numbers, int lost, bool root)
    {
        if (numbers.Length - lost <= 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        var total = 0d;
        foreach (var number in numbers)
        {
            total += number;
        }

        var mean = total / numbers.Length;
        var sum = 0d;
        foreach (var number in numbers)
        {
            sum += (number - mean) * (number - mean);
        }

        var variance = sum / (numbers.Length - lost);
        if (root)
        {
            return Number(Math.Sqrt(variance));
        }

        return Number(variance);
    }

    static FormulaValue Kth(FunctionArguments args, bool largest)
    {
        var evaluator = args.Evaluator;
        if (PickedValues.Read(evaluator, args.Node(0))?.Numbers() is { } picked)
        {
            return picked.Error is { } first ? Error(first) : Kth(picked.Sorted, args.Number(1), largest);
        }

        var numbers = evaluator.Book.Memory.Rent();
        try
        {
            if (TryArray(args, numbers))
            {
                return Kth(numbers, args.Number(1), largest);
            }

            var raw = args.Raw(0);
            if (raw.IsReference)
            {
                return Kth(args, raw.Area, numbers, largest);
            }

            foreach (var value in evaluator.ToArray(raw))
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

            return Kth(numbers, args.Number(1), largest);
        }
        finally
        {
            evaluator.Book.Memory.Return(numbers);
        }
    }

    static FormulaValue Kth(FunctionArguments args, FormulaArea area, List<double> numbers, bool largest)
    {
        var evaluator = args.Evaluator;
        if (evaluator.Run(area) is { } run)
        {
            var tally = evaluator.Tally(run, area.LastRow);
            if (tally.Error is { } failed)
            {
                return Error(failed);
            }

            // Worked out first: it can be a formula that asks for the numbers in order of size itself.
            var k = args.Number(1);
            return Kth(run.Sorted(tally.Numbers), k, largest);
        }

        if (evaluator.Sized(area) is var (sized, within, wrong))
        {
            if (wrong is { } known)
            {
                return Error(known);
            }

            var place = Place(within.To - within.From, args.Number(1), largest);
            return place.IsError ? place : Number(sized.At(within, (int) place.Number));
        }

        return evaluator.Numbers(area, RangeFilter.None, numbers) is { } error
            ? Error(error)
            : Kth(numbers, args.Number(1), largest);
    }

    static FormulaValue Kth(List<double> numbers, FormulaValue k, bool largest)
    {
        var place = Place(numbers.Count, k, largest);
        return place.IsError ? place : Number(SortedNumbers.At(CollectionsMarshal.AsSpan(numbers), (int) place.Number));
    }

    static FormulaValue Kth(ReadOnlySpan<double> sorted, FormulaValue k, bool largest)
    {
        var place = Place(sorted.Length, k, largest);
        return place.IsError ? place : Number(sorted[(int) place.Number]);
    }

    // Which of so many numbers in order of size is asked for, counted from 0.
    static FormulaValue Place(int count, FormulaValue k, bool largest)
    {
        if (k.IsError)
        {
            return k;
        }

        if (k.Number < 1 ||
            k.Number > count)
        {
            return Error(FormulaError.Number);
        }

        // Between two places both take the smaller number: SMALL(r, 1.9) is the first, LARGE(r, 1.1) the second.
        return Number(largest ? count - Math.Ceiling(k.Number) : Math.Floor(k.Number) - 1);
    }

    static FormulaValue Rank(FunctionArguments args, bool average)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        var order = args.Number(2, 0);
        if (order.IsError)
        {
            return order;
        }

        var raw = args.Raw(1);
        if (!raw.IsReference)
        {
            return Error(FormulaError.Value);
        }

        int less;
        int same;
        int count;
        if (args.Evaluator.Run(raw.Area) is { } run)
        {
            count = args.Evaluator.Tally(run, raw.Area.LastRow).Numbers;
            var sorted = run.Sorted(count);
            less = SortedNumbers.Below(sorted, number.Number);
            same = SortedNumbers.UpTo(sorted, number.Number) - less;
        }
        else if (args.Evaluator.Sized(raw.Area) is var (sized, within, _))
        {
            count = within.To - within.From;
            less = sized.Below(within, number.Number);
            same = sized.UpTo(within, number.Number) - less;
        }
        else
        {
            less = 0;
            same = 0;
            count = 0;
            foreach (var (_, value) in args.Evaluator.Cells(raw.Area))
            {
                if (!value.IsNumber)
                {
                    continue;
                }

                count++;
                if (value.Number < number.Number)
                {
                    less++;
                }
                else if (value.Number == number.Number)
                {
                    same++;
                }
            }
        }

        if (same == 0)
        {
            return Error(FormulaError.NotAvailable);
        }

        // With an order given it counts from the least.
        var ahead = order.Number == 0 ? count - less - same : less;
        if (average)
        {
            return Number(ahead + (same + 1) / 2d);
        }

        return Number(ahead + 1);
    }

    // SUBTOTAL leaves out the cells of its ranges that are subtotals themselves, so a total of totals
    // is not counted twice, and with 101-111 the rows that are hidden.
    static FormulaValue Subtotal(FunctionArguments args)
    {
        var which = args.Number(0);
        if (which.IsError)
        {
            return which;
        }

        var code = (int) Math.Truncate(which.Number);
        var filter = code > 100 ? RangeFilter.SubtotalsAndHidden : RangeFilter.Subtotals;
        code %= 100;
        if (code is < 1 or > 11)
        {
            return Error(FormulaError.Value);
        }

        for (var index = 1; index < args.Count; index++)
        {
            var raw = args.Raw(index);
            if (!raw.IsReference)
            {
                return raw.IsError ? raw : Error(FormulaError.Value);
            }
        }

        switch (code)
        {
            case 7:
                return Subtotal(args, filter, SampleDeviation);
            case 8:
                return Subtotal(args, filter, PopulationDeviation);
            case 10:
                return Subtotal(args, filter, SampleVariance);
            case 11:
                return Subtotal(args, filter, PopulationVariance);
        }

        var part = code switch
        {
            1 or 9 => RangePart.Sum,
            6 => RangePart.Product,
            _ => RangePart.Counts
        };
        var tally = new RangeTally();
        for (var index = 1; index < args.Count; index++)
        {
            Tally(args.Evaluator, args.Raw(index).Area, part, filter, index == 1, ref tally);
        }

        // The two that count do not mind an error.
        if (code == 2)
        {
            return Number(tally.Numbers);
        }

        if (code == 3)
        {
            return Number(tally.Filled);
        }

        if (tally.Error is { } error)
        {
            return Error(error);
        }

        return code switch
        {
            1 => Average(tally),
            4 => Number(tally.Most),
            5 => Number(tally.Least),
            6 => Number(tally.Product),
            _ => Number(tally.Total)
        };
    }

    static FormulaValue Subtotal(FunctionArguments args, RangeFilter filter, Summarise summarise)
    {
        var evaluator = args.Evaluator;
        if (args.Count == 2)
        {
            return Summary(evaluator, args.Raw(1).Area, filter, summarise, false);
        }

        var numbers = evaluator.Book.Memory.Rent();
        try
        {
            for (var index = 1; index < args.Count; index++)
            {
                if (evaluator.Numbers(args.Raw(index).Area, filter, numbers) is { } error)
                {
                    return Error(error);
                }
            }

            return Summarised(numbers, summarise, false);
        }
        finally
        {
            evaluator.Book.Memory.Return(numbers);
        }
    }
}
