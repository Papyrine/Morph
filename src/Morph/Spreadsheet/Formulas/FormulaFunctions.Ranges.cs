using System.Runtime.InteropServices;

// What the functions over ranges read of them: a tally, or the numbers themselves.
static partial class FormulaFunctions
{
    /// <summary>
    /// The arguments added up as SUM reads them: in ranges and arrays only the numbers, typed as arguments
    /// the logicals and the text that reads as a number too. An error anywhere is the result.
    /// <paramref name="ordered"/> is for what depends on the order it is added in, a sum or a product,
    /// where only the first range can be one remembered: what comes after is added to it cell by cell.
    /// </summary>
    static RangeTally Tally(FunctionArguments args, bool ordered)
    {
        var tally = new RangeTally();
        for (var index = 0; index < args.Count && tally.Error == null; index++)
        {
            if (args.IsMissing(index))
            {
                tally.Add(0d);
                continue;
            }

            var raw = args.Raw(index);
            if (raw.IsReference)
            {
                Tally(args.Evaluator, raw.Area, RangeFilter.None, ordered && index > 0, ref tally);
                continue;
            }

            if (raw.IsArray)
            {
                foreach (var value in raw.Array)
                {
                    tally.Add(value);
                }

                continue;
            }

            var number = FormulaCoercion.ToNumber(raw, args.DateSystem);
            if (number.IsError)
            {
                tally.Fail(number.Error);
                break;
            }

            tally.Add(number.Number);
        }

        return tally;
    }

    static void Tally(FormulaEvaluator evaluator, FormulaArea area, RangeFilter filter, bool goOn, ref RangeTally tally)
    {
        if (goOn)
        {
            evaluator.Add(area, filter, ref tally);
            return;
        }

        if (tally.IsEmpty)
        {
            tally = evaluator.Tally(area, filter);
            return;
        }

        tally.Join(evaluator.Tally(area, filter));
    }

    // What a function makes of the numbers of its arguments, which it asks for in order of size or as
    // they are read.
    static FormulaValue Summary(FunctionArguments args, Summarise summarise, bool inOrder = false)
    {
        var evaluator = args.Evaluator;
        if (args.Count == 1 &&
            args.Raw(0) is {IsReference: true} range)
        {
            return Summary(evaluator, range.Area, RangeFilter.None, summarise, inOrder);
        }

        var numbers = evaluator.Book.Memory.Rent();
        try
        {
            for (var index = 0; index < args.Count; index++)
            {
                if (Numbers(args, index, numbers) is { } error)
                {
                    return Error(error);
                }
            }

            return Summarised(numbers, summarise, inOrder);
        }
        finally
        {
            evaluator.Book.Memory.Return(numbers);
        }
    }

    static FormulaValue Summary(FormulaEvaluator evaluator, FormulaArea area, RangeFilter filter, Summarise summarise, bool inOrder)
    {
        if (evaluator.Run(area, filter) is { } run)
        {
            var tally = evaluator.Tally(run, area.LastRow);
            if (tally.Error is { } error)
            {
                return Error(error);
            }

            return run.Summary(summarise, tally.Numbers, inOrder);
        }

        var numbers = evaluator.Book.Memory.Rent();
        try
        {
            if (evaluator.Numbers(area, filter, numbers) is { } error)
            {
                return Error(error);
            }

            return Summarised(numbers, summarise, inOrder);
        }
        finally
        {
            evaluator.Book.Memory.Return(numbers);
        }
    }

    static FormulaValue Summarised(List<double> numbers, Summarise summarise, bool inOrder)
    {
        if (inOrder)
        {
            numbers.Sort();
        }

        return summarise(CollectionsMarshal.AsSpan(numbers));
    }

    // The numbers of one argument, read as Tally reads them, or the error that stops it.
    static FormulaError? Numbers(FunctionArguments args, int index, List<double> into)
    {
        if (args.IsMissing(index))
        {
            into.Add(0);
            return null;
        }

        var raw = args.Raw(index);
        if (raw.IsReference)
        {
            return args.Evaluator.Numbers(raw.Area, RangeFilter.None, into);
        }

        if (raw.IsArray)
        {
            foreach (var value in raw.Array)
            {
                if (value.IsError)
                {
                    return value.Error;
                }

                if (value.IsNumber)
                {
                    into.Add(value.Number);
                }
            }

            return null;
        }

        var number = FormulaCoercion.ToNumber(raw, args.DateSystem);
        if (number.IsError)
        {
            return number.Error;
        }

        into.Add(number.Number);
        return null;
    }
}
