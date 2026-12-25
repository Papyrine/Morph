// LET and LAMBDA, and the functions that are given one: MAP, REDUCE, SCAN, BYROW, BYCOL and MAKEARRAY.
static partial class FormulaFunctions
{
    // The most values an array is made with here. Excel makes more, and what it made is then kept.
    const int mostMade = 1 << 22;

    static void RegisterLambdas(Action<FormulaFunction> add)
    {
        add(Placed(new("LET", 3, 253, _ => _.Evaluator.Let(_))) with
        {
            Picks = true
        });
        add(Placed(new("LAMBDA", 1, 254, _ => _.Evaluator.Lambda(_))));
        add(Placed(new("ISOMITTED", 1, 1, _ => FormulaValue.FromBoolean(_.Evaluator.IsOmitted(_.Node(0))))));
        add(Placed(new("MAP", 2, 254, Map)));
        add(Placed(new("REDUCE", 3, 3, _ => Accumulated(_, false))));
        add(Placed(new("SCAN", 3, 3, _ => Accumulated(_, true))));
        add(Placed(new("BYROW", 2, 2, _ => ByLine(_, true))));
        add(Placed(new("BYCOL", 2, 2, _ => ByLine(_, false))));
        add(Placed(new("MAKEARRAY", 3, 3, MakeArray)));
    }

    // A function that is given to another as its last argument, if it can be asked with so many values.
    static FormulaLambda? Given(FunctionArguments args, int values) =>
        args.Raw(args.Count - 1).Lambda is { } lambda && lambda.Takes(values) ? lambda : null;

    // The one value that a function came to, a cell's being what is in it; null where it is more.
    static FormulaValue? Single(FormulaEvaluator evaluator, FormulaValue value)
    {
        if (value is {IsReference: true, Area: {IsSingleCell: true} area})
        {
            return evaluator.CellValue(area.Sheet, area.FirstRow, area.FirstColumn);
        }

        return value.IsReference || value.IsReferences || value.IsArray ? null : value;
    }

    // What a function is given of a range or an array for one place in it: the cell itself, of which ROW can be asked.
    static FormulaValue Place(FormulaValue source, int row, int column)
    {
        if (source.IsReference)
        {
            var area = source.Area;
            return FormulaValue.FromArea(FormulaArea.Cell(area.Sheet, area.FirstRow + row, area.FirstColumn + column));
        }

        return source.IsArray ? source.Array[row, column] : source;
    }

    // An argument that is gone through place by place, a whole column of it as far as there is anything in one.
    static FormulaValue Source(FunctionArguments args, int index)
    {
        var raw = args.Raw(index);
        return raw.IsReference ? FormulaValue.FromArea(args.Evaluator.Bounded(raw.Area)) : raw;
    }

    static (int Rows, int Columns) Shape(FormulaValue source)
    {
        if (source.IsReference)
        {
            return (source.Area.Rows, source.Area.Columns);
        }

        return source.IsArray ? (source.Array.GetLength(0), source.Array.GetLength(1)) : (1, 1);
    }

    // Each place of some arrays together. Past the end of a smaller one is #N/A, without the function being asked.
    static FormulaValue Map(FunctionArguments args)
    {
        if (Given(args, args.Count - 1) is not { } lambda)
        {
            return Error(FormulaError.Value);
        }

        var evaluator = args.Evaluator;
        var sources = new FormulaValue[args.Count - 1];
        var shapes = new (int Rows, int Columns)[sources.Length];
        for (var index = 0; index < sources.Length; index++)
        {
            sources[index] = Source(args, index);
            if (sources[index].IsError)
            {
                return sources[index];
            }

            shapes[index] = Shape(sources[index]);
        }

        var result = new FormulaValue[shapes.Max(_ => _.Rows), shapes.Max(_ => _.Columns)];
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                if (shapes.Any(_ => r >= _.Rows || c >= _.Columns))
                {
                    result[r, c] = Error(FormulaError.NotAvailable);
                    continue;
                }

                var values = new FormulaValue?[sources.Length];
                for (var index = 0; index < values.Length; index++)
                {
                    values[index] = Place(sources[index], r, c);
                }

                if (Single(evaluator, evaluator.Invoke(lambda, values)) is not { } value)
                {
                    return Error(FormulaError.Calc);
                }

                result[r, c] = value;
            }
        }

        return FormulaValue.FromArray(result);
    }

    // REDUCE, what is left of an array gone through row by row, and SCAN, what there was after each of its values. With
    // nothing to start from the first of them is what they start from.
    static FormulaValue Accumulated(FunctionArguments args, bool each)
    {
        if (Given(args, 2) is not { } lambda)
        {
            return Error(FormulaError.Value);
        }

        var source = Source(args, 1);
        if (source.IsError)
        {
            return source;
        }

        var evaluator = args.Evaluator;
        FormulaValue? accumulated = args.IsMissing(0) ? null : args.Raw(0);
        var (rows, columns) = Shape(source);
        var result = each ? new FormulaValue[rows, columns] : null;
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var value = Place(source, r, c);
                var next = accumulated is { } before ? evaluator.Invoke(lambda, before, value) : value;
                if (result != null)
                {
                    if (Single(evaluator, next) is not { } single)
                    {
                        return Error(FormulaError.Calc);
                    }

                    next = single;
                    result[r, c] = single;
                }

                accumulated = next;
            }
        }

        return result == null ? accumulated!.Value : FormulaValue.FromArray(result);
    }

    // One value for each row of an array, or for each column.
    static FormulaValue ByLine(FunctionArguments args, bool byRow)
    {
        if (Given(args, 1) is not { } lambda)
        {
            return Error(FormulaError.Value);
        }

        var source = Source(args, 0);
        if (source.IsError)
        {
            return source;
        }

        var evaluator = args.Evaluator;
        var (rows, columns) = Shape(source);
        var lines = byRow ? rows : columns;
        var result = byRow ? new FormulaValue[lines, 1] : new FormulaValue[1, lines];
        for (var line = 0; line < lines; line++)
        {
            if (Single(evaluator, evaluator.Invoke(lambda, Line(source, line, byRow))) is not { } value)
            {
                return Error(FormulaError.Calc);
            }

            result[byRow ? line : 0, byRow ? 0 : line] = value;
        }

        return FormulaValue.FromArray(result);
    }

    // A row of a range, itself a range, or of an array; or a column.
    static FormulaValue Line(FormulaValue source, int line, bool isRow)
    {
        if (source.IsReference)
        {
            var area = source.Area;
            return FormulaValue.FromArea(isRow
                ? area with {FirstRow = area.FirstRow + line, LastRow = area.FirstRow + line}
                : area with {FirstColumn = area.FirstColumn + line, LastColumn = area.FirstColumn + line});
        }

        if (!source.IsArray)
        {
            return source;
        }

        return FormulaValue.FromArray(isRow ? RowOf(source.Array, line) : ColumnOf(source.Array, line));
    }

    static FormulaValue MakeArray(FunctionArguments args)
    {
        if (Given(args, 2) is not { } lambda)
        {
            return Error(FormulaError.Value);
        }

        var evaluator = args.Evaluator;
        var rows = args.Number(0, 1);
        var columns = args.Number(1, 1);
        if (rows.IsError ||
            columns.IsError)
        {
            return rows.IsError ? rows : columns;
        }

        if (!IsSize(rows.Number, CellReference.MaxRow) ||
            !IsSize(columns.Number, CellReference.MaxColumn))
        {
            return Error(FormulaError.Value);
        }

        if (rows.Number * columns.Number > mostMade)
        {
            return TooMany(evaluator);
        }

        var result = new FormulaValue[(int) rows.Number, (int) columns.Number];
        for (var r = 0; r < result.GetLength(0); r++)
        {
            for (var c = 0; c < result.GetLength(1); c++)
            {
                if (Single(evaluator, evaluator.Invoke(lambda, Number(r + 1), Number(c + 1))) is not { } value)
                {
                    return Error(FormulaError.Calc);
                }

                result[r, c] = value;
            }
        }

        return FormulaValue.FromArray(result);
    }

    static bool IsSize(double size, int most) =>
        size >= 1 &&
        size <= most &&
        size == Math.Floor(size);

    // An array that there is no sense in making here: what Excel made of it is kept.
    static FormulaValue TooMany(FormulaEvaluator evaluator)
    {
        evaluator.Unsupported = true;
        return Error(FormulaError.Value);
    }
}
