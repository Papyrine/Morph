// COUNTIF, SUMIFS and the rest: what stands where a criterion holds.
static partial class FormulaFunctions
{
    // An array of criteria counts for each: SUMPRODUCT(1/COUNTIF(r, r&"")) is how many different values
    // r holds, as inventory-list-accessibility-guide counts its bins.
    static FormulaValue CountIf(FunctionArguments args)
    {
        var criteria = args.Evaluator.Operand(args.Raw(1));
        if (!criteria.IsArray)
        {
            return CountMatching(args, args.Evaluator.Scalar(criteria));
        }

        if (!args.Evaluator.Book.Remembers)
        {
            return FormulaEvaluator.Map(criteria, _ => CountMatching(args, _));
        }

        // A value that stands in the range more than once is asked for as often.
        var counts = new Dictionary<(FormulaValueKind, double, string), FormulaValue>();
        return FormulaEvaluator.Map(
            criteria,
            _ =>
            {
                ref var count = ref System.Runtime.InteropServices.CollectionsMarshal.GetValueRefOrAddDefault(
                    counts,
                    (_.Kind, _.IsError ? (int) _.Error : _.Number, _.Text),
                    out var isKnown);
                if (!isKnown)
                {
                    count = CountMatching(args, _);
                }

                return count;
            });
    }

    static FormulaValue CountMatching(FunctionArguments args, FormulaValue criterion)
    {
        var wanted = FormulaCriterion.Parse(criterion, args.DateSystem);
        var raw = args.Raw(0);
        if (raw is
            {
                IsReference: false,
                IsArray: false
            })
        {
            return Error(FormulaError.Value);
        }

        // Every cell of the range as it is written, down to the last of a whole column, counts where the
        // criterion matches blank.
        var (rows, columns) = Declared(raw);
        return Number(Matching(args.Evaluator, [raw], [wanted], null, rows, columns, ConditionalKind.Count).Matched);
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
        var criteria = new List<FormulaCriterion>();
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
            criteria.Add(FormulaCriterion.Parse(args.Scalar(index + 1), args.DateSystem));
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

        // Only as far as any of the ranges has cells: past that every range is blank.
        var (rows, columns) = Declared(ranges[0]);
        var (filledRows, filledColumns) = (0, 0);
        foreach (var range in values is { } valueRange ? [.. ranges, valueRange] : ranges)
        {
            if (Declared(range) != (rows, columns))
            {
                return Error(FormulaError.Value);
            }

            var size = Size(evaluator, range);
            filledRows = Math.Max(filledRows, size.Rows);
            filledColumns = Math.Max(filledColumns, size.Columns);
        }

        return Result(kind, Matching(evaluator, ranges, criteria, values, Math.Min(rows, filledRows), Math.Min(columns, filledColumns), kind));
    }

    // What stands where every criterion holds, in the first rows and columns of ranges that have as many.
    static ConditionalTally Matching(
        FormulaEvaluator evaluator,
        IReadOnlyList<FormulaValue> ranges,
        IReadOnlyList<FormulaCriterion> criteria,
        FormulaValue? values,
        int rows,
        int columns,
        ConditionalKind kind)
    {
        if (ranges.All(_ => Settled(evaluator, _)) &&
            (values is not { } wanted || Settled(evaluator, wanted)))
        {
            var pairs = ranges.Zip(criteria, (range, criterion) => (range.Area, criterion)).ToList();
            return new Conditions(evaluator, pairs, values?.Area, columns, kind).Tally(rows);
        }

        // An array, or cells that are only worked out as they are come to.
        var tally = new ConditionalTally();
        for (var row = 0; row < rows; row++)
        {
            for (var column = 0; column < columns; column++)
            {
                var all = true;
                for (var index = 0; index < ranges.Count && all; index++)
                {
                    all = criteria[index].Matches(At(evaluator, ranges[index], row, column));
                }

                if (!all)
                {
                    continue;
                }

                tally.Matched++;
                if (values is { } added)
                {
                    tally.Values.Add(At(evaluator, added, row, column));
                    if (tally.Values.Error != null)
                    {
                        return tally;
                    }
                }
            }
        }

        return tally;
    }

    static bool Settled(FormulaEvaluator evaluator, FormulaValue range) =>
        range.IsReference &&
        evaluator.Book.Settle(range.Area) &&
        range.Area.Sheet >= 0 &&
        range.Area.Sheet < evaluator.Book.Sheets.Count;

    static FormulaValue Result(ConditionalKind kind, ConditionalTally tally)
    {
        if (tally.Values.Error is { } error)
        {
            return Error(error);
        }

        switch (kind)
        {
            case ConditionalKind.Count:
                return Number(tally.Matched);
            case ConditionalKind.Sum:
                return Number(tally.Values.Sum);
            case ConditionalKind.Average:
                if (tally.Values.Numbers == 0)
                {
                    return Error(FormulaError.DivideByZero);
                }

                return Number(tally.Values.Sum / tally.Values.Numbers);
            case ConditionalKind.Min:
                return Number(tally.Values.Least);
            default:
                return Number(tally.Values.Most);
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

        var (rows, columns) = Size(args.Evaluator, range);
        return Result(kind, Matching(args.Evaluator, [range], [wanted], values, rows, columns, kind));
    }
}
