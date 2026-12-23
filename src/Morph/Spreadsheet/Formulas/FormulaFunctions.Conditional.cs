// COUNTIF, SUMIFS and the rest: what stands where a criterion holds.
static partial class FormulaFunctions
{
    // An array of criteria counts for each: SUMPRODUCT(1/COUNTIF(r, r&"")) is how many different values
    // r holds, as inventory-list-accessibility-guide counts its bins.
    static FormulaValue CountIf(FunctionArguments args)
    {
        var criteria = args.Evaluator.Operand(args.Raw(1));
        if (criteria.IsArray)
        {
            return FormulaEvaluator.Map(criteria, _ => CountMatching(args, _));
        }

        return CountMatching(args, args.Evaluator.Scalar(criteria));
    }

    static FormulaValue CountMatching(FunctionArguments args, FormulaValue criterion)
    {
        var wanted = FormulaCriterion.Parse(criterion, args.DateSystem);
        var raw = args.Raw(0);
        if (raw.IsArray)
        {
            var inArray = 0;
            foreach (var value in raw.Array)
            {
                if (wanted.Matches(value))
                {
                    inArray++;
                }
            }

            return Number(inArray);
        }

        if (!raw.IsReference)
        {
            return Error(FormulaError.Value);
        }

        var area = raw.Area;
        var count = 0d;
        var present = 0;
        foreach (var (_, value) in args.Evaluator.Cells(area))
        {
            present++;
            if (wanted.Matches(value))
            {
                count++;
            }
        }

        // The cells there are none of match a criterion that matches blank.
        if (wanted.Matches(FormulaValue.Blank))
        {
            count += (double) area.Rows * area.Columns - present;
        }

        return Number(count);
    }

    enum ConditionalKind
    {
        Count,
        Sum,
        Average,
        Min,
        Max
    }

    // COUNTIFS, SUMIFS and the rest: pairs of a range and its criterion from `first`, every range the
    // same size, the value range (if any) first.
    static FormulaValue Conditional(FunctionArguments args, int first, ConditionalKind kind)
    {
        if ((args.Count - first) % 2 != 0)
        {
            return Error(FormulaError.Value);
        }

        var evaluator = args.Evaluator;
        var ranges = new List<FormulaValue>();
        var tests = new List<FormulaCriterion>();
        for (var index = first; index < args.Count; index += 2)
        {
            var range = args.Raw(index);
            if (range is
                {
                    IsReference: false,
                    IsArray: false
                })
            {
                return Error(FormulaError.Value);
            }

            ranges.Add(range);
            var criterion = args.Scalar(index + 1);
            tests.Add(FormulaCriterion.Parse(criterion, args.DateSystem));
        }

        FormulaValue? values = null;
        if (first == 1)
        {
            values = args.Raw(0);
            if (values.Value is
                {
                    IsReference: false,
                    IsArray: false
                })
            {
                return Error(FormulaError.Value);
            }
        }

        var every = new List<FormulaValue>(ranges);
        if (values is { } valueRange)
        {
            every.Add(valueRange);
        }

        var (rows, columns) = Declared(ranges[0]);
        foreach (var range in every)
        {
            if (Declared(range) != (rows, columns))
            {
                return Error(FormulaError.Value);
            }
        }

        // Only as far as any of the ranges has cells: past that every range is blank.
        var reach = every.Select(_ => Size(evaluator, _)).ToList();
        var bounded = (Rows: Math.Min(rows, reach.Max(_ => _.Rows)), Columns: Math.Min(columns, reach.Max(_ => _.Columns)));

        var count = 0;
        var total = 0d;
        var extreme = double.NaN;
        for (var r = 0; r < bounded.Rows; r++)
        {
            for (var c = 0; c < bounded.Columns; c++)
            {
                var all = true;
                for (var index = 0; index < ranges.Count && all; index++)
                {
                    all = tests[index].Matches(At(evaluator, ranges[index], r, c));
                }

                if (!all)
                {
                    continue;
                }

                if (values is not { } source)
                {
                    count++;
                    continue;
                }

                var value = At(evaluator, source, r, c);
                if (value.IsError)
                {
                    return value;
                }

                if (!value.IsNumber)
                {
                    continue;
                }

                count++;
                total += value.Number;
                if (double.IsNaN(extreme) ||
                    (kind == ConditionalKind.Max && value.Number > extreme) ||
                    (kind == ConditionalKind.Min && value.Number < extreme))
                {
                    extreme = value.Number;
                }
            }
        }

        switch (kind)
        {
            case ConditionalKind.Count:
                return Number(count);
            case ConditionalKind.Sum:
                return Number(total);
            case ConditionalKind.Average:
                if (count == 0)
                {
                    return Error(FormulaError.DivideByZero);
                }

                return Number(total / count);
            default:
                if (double.IsNaN(extreme))
                {
                    return Number(0);
                }

                return Number(extreme);
        }
    }

    // A range's size as written, whole columns and all.
    static (int Rows, int Columns) Declared(FormulaValue range)
    {
        if (range.IsReference)
        {
            return (range.Area.Rows, range.Area.Columns);
        }

        return (range.Array.GetLength(0), range.Array.GetLength(1));
    }

    static FormulaValue SumIf(FunctionArguments args) =>
        IfWithValues(args, ConditionalKind.Sum);

    static FormulaValue AverageIf(FunctionArguments args) =>
        IfWithValues(args, ConditionalKind.Average);

    // SUMIF and AVERAGEIF: the values are the range itself, or a range of the same size starting where
    // the third argument starts, whatever size it is written as — as Excel reads it.
    static FormulaValue IfWithValues(FunctionArguments args, ConditionalKind kind)
    {
        var range = args.Raw(0);
        if (range is
            {
                IsReference: false,
                IsArray: false
            })
        {
            return Error(FormulaError.Value);
        }

        var wanted = FormulaCriterion.Parse(args.Scalar(1), args.DateSystem);
        var values = range;
        if (!args.IsMissing(2))
        {
            values = args.Raw(2);
            if (values.IsReference &&
                range.IsReference)
            {
                var start = values.Area;
                values = FormulaValue.FromArea(new(start.Sheet, start.FirstRow, start.FirstColumn, start.FirstRow + range.Area.Rows - 1, start.FirstColumn + range.Area.Columns - 1));
            }
        }

        var evaluator = args.Evaluator;
        var (rows, columns) = Size(evaluator, range);
        var count = 0;
        var total = 0d;
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                if (!wanted.Matches(At(evaluator, range, r, c)))
                {
                    continue;
                }

                var value = At(evaluator, values, r, c);
                if (value.IsError)
                {
                    return value;
                }

                if (value.IsNumber)
                {
                    count++;
                    total += value.Number;
                }
            }
        }

        if (kind == ConditionalKind.Sum)
        {
            return Number(total);
        }

        if (count == 0)
        {
            return Error(FormulaError.DivideByZero);
        }

        return Number(total / count);
    }
}
