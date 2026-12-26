// AGGREGATE: SUBTOTAL's summaries and those that take a second number, with what is to be passed over said.
static partial class FormulaFunctions
{
    static void RegisterAggregate(Action<FormulaFunction> add) =>
        add(Taking(new("AGGREGATE", 3, 255, Aggregate), ArgumentKind.Each, ArgumentKind.Each, ArgumentKind.Array));

    static FormulaValue Aggregate(FunctionArguments args)
    {
        var which = args.Number(0);
        if (which.IsError)
        {
            return which;
        }

        var option = args.Number(1);
        if (option.IsError)
        {
            return option;
        }

        var code = (int) Math.Truncate(which.Number);
        var passed = (int) Math.Truncate(option.Number);
        if (code is < 1 or > 19 ||
            passed is < 0 or > 7)
        {
            return Error(FormulaError.Value);
        }

        var withoutErrors = passed is 2 or 3 or 6 or 7;
        var values = new List<FormulaValue>();
        if (code >= 14)
        {
            if (args.Count != 4)
            {
                return Error(FormulaError.Value);
            }

            // Which place it is to be is one number, or an array of them.
            var second = args.Raw(3);
            if (second is {IsReference: true, Area.IsSingleCell: false})
            {
                return Error(FormulaError.Value);
            }

            return Gather(args, 2, passed, true, values) ??
                   FormulaEvaluator.Map(second.IsReference ? args.Scalar(3) : second, Picked);
        }

        for (var index = 2; index < args.Count; index++)
        {
            if (Gather(args, index, passed, false, values) is { } error)
            {
                return error;
            }
        }

        return Aggregated(code, values, withoutErrors, 0);

        FormulaValue Picked(FormulaValue value)
        {
            var place = FormulaCoercion.ToNumber(value, args.DateReading);
            return place.IsError ? place : Aggregated(code, values, withoutErrors, place.Number);
        }
    }

    // The values of an argument but for those passed over; an error where it is no cells and has to be some.
    static FormulaValue? Gather(FunctionArguments args, int index, int passed, bool takesArray, List<FormulaValue> values)
    {
        var raw = args.Raw(index);
        if (!raw.IsReference)
        {
            if (raw.IsError ||
                !takesArray)
            {
                return raw.IsError ? raw : Error(FormulaError.Value);
            }

            foreach (var value in args.Array(index))
            {
                values.Add(value);
            }

            return null;
        }

        var withoutHidden = passed is 1 or 3 or 5 or 7;
        var withoutNested = passed < 4;
        var evaluator = args.Evaluator;
        foreach (var (cell, value) in evaluator.Cells(raw.Area))
        {
            if (value.IsBlank ||
                (withoutNested && cell.Subtotal) ||
                (withoutHidden && evaluator.Book.RowHidden(raw.Area.Sheet, cell.Row)))
            {
                continue;
            }

            values.Add(value);
        }

        return null;
    }

    static FormulaValue Aggregated(int code, List<FormulaValue> values, bool withoutErrors, double second)
    {
        if (code == 3)
        {
            return Number(values.Count(_ => !withoutErrors || !_.IsError));
        }

        var numbers = new List<double>();
        foreach (var value in values)
        {
            if (value.IsNumber)
            {
                numbers.Add(value.Number);
            }
            else if (value.IsError &&
                     !withoutErrors &&
                     code != 2)
            {
                return value;
            }
        }

        switch (code)
        {
            case 1:
                return numbers.Count == 0 ? Error(FormulaError.DivideByZero) : Number(numbers.Sum() / numbers.Count);
            case 2:
                return Number(numbers.Count);
            case 4:
                return Number(numbers.Count == 0 ? 0 : numbers.Max());
            case 5:
                return Number(numbers.Count == 0 ? 0 : numbers.Min());
            case 6:
                return Number(numbers.Count == 0 ? 0 : numbers.Aggregate(1d, (product, each) => product * each));
            case 7:
                return Summarised(numbers, SampleDeviation, false);
            case 8:
                return Summarised(numbers, PopulationDeviation, false);
            case 9:
                return Number(numbers.Sum());
            case 10:
                return Summarised(numbers, SampleVariance, false);
            case 11:
                return Summarised(numbers, PopulationVariance, false);
            case 13:
                return MostCommon(numbers);
        }

        numbers.Sort();
        return code switch
        {
            12 => numbers.Count == 0 ? Error(FormulaError.Number) : Percentile(new(numbers), 0.5, false),
            14 => Placed(numbers, numbers.Count - (int) Math.Clamp(Math.Ceiling(second), -1, int.MaxValue)),
            15 => Placed(numbers, (int) Math.Clamp(Math.Ceiling(second), 0, int.MaxValue) - 1),
            16 => Percentile(new(numbers), second, false),
            17 => Quartile(new(numbers), second, false),
            18 => Percentile(new(numbers), second, true),
            _ => Quartile(new(numbers), second, true)
        };
    }

    static FormulaValue Placed(List<double> sorted, int place) =>
        place < 0 || place >= sorted.Count ? Error(FormulaError.Number) : Number(sorted[place]);

    // The number there is most of, the first of several.
    static FormulaValue MostCommon(List<double> numbers)
    {
        var counts = new Dictionary<double, int>();
        var most = 1;
        double? found = null;
        foreach (var number in numbers)
        {
            counts[number] = counts.GetValueOrDefault(number) + 1;
        }

        foreach (var number in numbers)
        {
            if (counts[number] > most)
            {
                most = counts[number];
                found = number;
            }
        }

        return found is { } value ? Number(value) : Error(FormulaError.NotAvailable);
    }

    /// <summary>
    /// What so much of the numbers is below, from 0 to 1, between two of them where it is at neither:
    /// PERCENTILE.INC's, or with <paramref name="exclusive"/> PERCENTILE.EXC's.
    /// </summary>
    static FormulaValue Percentile(NumbersBySize sorted, double part, bool exclusive)
    {
        var place = exclusive ? part * (sorted.Count + 1) - 1 : part * (sorted.Count - 1);
        if (sorted.Count == 0 ||
            part is < 0 or > 1 or double.NaN ||
            place < 0 ||
            place > sorted.Count - 1)
        {
            return Error(FormulaError.Number);
        }

        var low = (int) Math.Floor(place);
        var past = place - low;
        return Number(past == 0 ? sorted.At(low) : sorted.At(low) + past * (sorted.At(low + 1) - sorted.At(low)));
    }

    static FormulaValue Quartile(NumbersBySize sorted, double quarter, bool exclusive)
    {
        var whole = Math.Truncate(quarter);
        return whole < 0 || whole > 4 ? Error(FormulaError.Number) : Percentile(sorted, whole / 4, exclusive);
    }
}
