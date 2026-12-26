// COUNTIF, SUMIFS and the rest: what stands where a criterion holds.
static partial class FormulaFunctions
{
    static FormulaValue CountIf(FunctionArguments args)
    {
        var wanted = FormulaCriterion.Parse(args.Scalar(1), args.DateReading);
        var raw = args.Raw(0);
        if (raw is
            {
                IsReference: false,
                IsArray: false
            })
        {
            return Error(FormulaError.Value);
        }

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
            criteria.Add(FormulaCriterion.Parse(args.Scalar(index + 1), args.DateReading));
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

        var (rows, columns) = Declared(ranges[0]);
        foreach (var range in values is { } valueRange ? [.. ranges, valueRange] : ranges)
        {
            if (Declared(range) != (rows, columns))
            {
                return Error(FormulaError.Value);
            }
        }

        return Result(kind, Matching(evaluator, ranges, criteria, values, rows, columns, kind));
    }

    // What stands where every criterion holds, in the first rows and columns of ranges that have as many. Every cell
    // of a range as it is written, down to the last of a whole column, counts where the criterion matches blank.
    static ConditionalTally Matching(
        FormulaEvaluator evaluator,
        IReadOnlyList<FormulaValue> ranges,
        IReadOnlyList<FormulaCriterion> criteria,
        FormulaValue? values,
        int rows,
        int columns,
        ConditionalKind kind)
    {
        var read = ranges;
        if (values is { } beside)
        {
            read = [.. ranges, beside];
        }

        var countsBlanks = values == null && criteria.All(_ => _.Matches(FormulaValue.Blank));
        var tally = new ConditionalTally();
        if (read.All(_ => Settled(evaluator, _)))
        {
            var across = Math.Max(1, Filled(evaluator, read, rows, columns).Columns);
            var pairs = ranges.Zip(criteria, (range, criterion) => (range.Area, criterion)).ToList();
            tally = new Conditions(evaluator, pairs, values?.Area, across, kind).Tally(rows);
            tally.Matched += countsBlanks ? (long) rows * (columns - across) : 0;
            return tally;
        }

        // An array, or cells that are only worked out as they are come to.
        for (var row = 0; row < rows; row++)
        {
            // Asked in every row, as an array formula that is worked out here can put cells further down.
            var (last, across) = Filled(evaluator, read, rows, columns);
            if (row >= last)
            {
                tally.Matched += countsBlanks ? (long) (rows - row) * columns : 0;
                break;
            }

            evaluator.WentThrough(1);
            tally.Matched += countsBlanks ? columns - across : 0;
            for (var column = 0; column < across; column++)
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

    // How many of the rows and the columns of some ranges there is anything in: past the last cell that any of the
    // sheets has there is only blank, and a whole column that reads itself is not to be gone down to its end.
    static (int Rows, int Columns) Filled(FormulaEvaluator evaluator, IReadOnlyList<FormulaValue> ranges, int rows, int columns)
    {
        var (filledRows, filledColumns) = (0, 0);
        foreach (var range in ranges)
        {
            if (!range.IsReference)
            {
                return (rows, columns);
            }

            var area = range.Area;
            if (area.Sheet >= 0 &&
                area.Sheet < evaluator.Book.Sheets.Count)
            {
                var sheet = evaluator.Book.Sheets[area.Sheet];
                filledRows = Math.Max(filledRows, sheet.MaxRow - area.FirstRow + 1);
                filledColumns = Math.Max(filledColumns, sheet.MaxColumn - area.FirstColumn + 1);
            }
        }

        return (Math.Min(rows, filledRows), Math.Min(columns, filledColumns));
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

        var wanted = FormulaCriterion.Parse(args.Scalar(1), args.DateReading);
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

        var (rows, columns) = Declared(range);
        return Result(kind, Matching(args.Evaluator, [range], [wanted], values, rows, columns, kind));
    }
}
