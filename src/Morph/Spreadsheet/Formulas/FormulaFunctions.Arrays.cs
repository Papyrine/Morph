using System.Runtime.InteropServices;

// The functions that answer with an array: FREQUENCY, UNIQUE and TRANSPOSE.
static partial class FormulaFunctions
{
    static void RegisterArrays(Action<FormulaFunction> add)
    {
        add(Taking(new("FREQUENCY", 2, 2, _ => Shared("FREQUENCY", _, Frequency)), ArgumentKind.Array));
        add(Taking(new("UNIQUE", 1, 3, _ => Shared("UNIQUE", _, Unique)), ArgumentKind.Array, ArgumentKind.One));
        add(Taking(new("TRANSPOSE", 1, 1, Transpose), ArgumentKind.Chosen));
    }

    // The array a function makes of some ranges, made once for all the formulas that take something from it, as
    // INDEX(UNIQUE(A2:A9),ROW()-1) filled down does.
    static FormulaValue Shared(string name, FunctionArguments args, Func<FunctionArguments, FormulaValue> make)
    {
        var evaluator = args.Evaluator;
        var parts = new List<OrderedKey.Part> {new(name)};
        for (var index = 0; index < args.Count; index++)
        {
            var raw = args.Raw(index);
            if (raw.IsReference &&
                evaluator.Book.Settle(raw.Area))
            {
                // What rests on TODAY or RAND in it makes the result rest on it too.
                evaluator.Tally(raw.Area, RangePart.Counts);
                parts.Add(new("cells", raw.Area));
                continue;
            }

            if (raw.IsReference ||
                raw.IsReferences ||
                raw.IsArray)
            {
                return make(args);
            }

            parts.Add(OrderedKey.Part.Of(args.IsMissing(index) ? "missing" : "value", raw));
        }

        return evaluator.Book.Memory
            .Array(new([.. parts]), () => make(args) is {IsArray: true} array ? new(array, parts) : null)
            ?.Values ?? make(args);
    }

    // How many numbers there are up to each of some limits and past the one before it, and last how many are past
    // them all. The counts stand in the order the limits are written, and a limit written again has none.
    static FormulaValue Frequency(FunctionArguments args)
    {
        if (args.IsMissing(0) ||
            args.IsMissing(1))
        {
            return Error(FormulaError.Value);
        }

        var numbers = new List<double>();
        if (Numbers(args, 0, numbers) is { } error)
        {
            return Error(error);
        }

        // An error among the limits is no limit, as a text is none.
        var limits = args.Array(1)
            .Cast<FormulaValue>()
            .Where(_ => _.IsNumber)
            .Select((value, place) => (value.Number, Place: place))
            .Order()
            .ToList();
        var counts = new int[Math.Max(limits.Count, 1) + 1];
        foreach (var number in numbers)
        {
            var from = 0;
            var to = limits.Count;
            while (from < to)
            {
                var middle = (from + to) / 2;
                if (limits[middle].Number < number)
                {
                    from = middle + 1;
                }
                else
                {
                    to = middle;
                }
            }

            counts[from < limits.Count ? limits[from].Place : counts.Length - 1]++;
        }

        var result = new FormulaValue[counts.Length, 1];
        for (var index = 0; index < counts.Length; index++)
        {
            result[index, 0] = Number(counts[index]);
        }

        return FormulaValue.FromArray(result);
    }

    // The rows that differ, or the columns, each as it first stands; or those alone that stand there once.
    static FormulaValue Unique(FunctionArguments args)
    {
        var raw = args.Raw(0);
        if (raw.IsError)
        {
            return raw;
        }

        var byColumn = args.Boolean(1, false);
        if (byColumn.IsError)
        {
            return byColumn;
        }

        var once = args.Boolean(2, false);
        if (once.IsError)
        {
            return once;
        }

        var evaluator = args.Evaluator;
        if (raw.IsReference &&
            !byColumn.Boolean &&
            evaluator.Distinct(raw.Area) is { } distinct)
        {
            var area = raw.Area;
            var rows = distinct.Among(area.FirstRow, area.LastRow, once.Boolean);
            if (rows.Count == 0)
            {
                return Error(FormulaError.Calc);
            }

            var taken = new FormulaValue[rows.Count, area.Columns];
            for (var r = 0; r < rows.Count; r++)
            {
                for (var c = 0; c < area.Columns; c++)
                {
                    taken[r, c] = evaluator.Book.Sheets[area.Sheet].Find(rows[r], area.FirstColumn + c)?.Value ?? FormulaValue.Blank;
                }
            }

            return FormulaValue.FromArray(taken);
        }

        var values = evaluator.ToArray(raw);
        var lines = new ArrayLines(values, byColumn.Boolean);
        var seen = new Dictionary<int, int>(lines);
        var order = new List<int>();
        for (var line = 0; line < lines.Count; line++)
        {
            ref var times = ref CollectionsMarshal.GetValueRefOrAddDefault(seen, line, out var isSeen);
            times++;
            if (!isSeen)
            {
                order.Add(line);
            }
        }

        if (once.Boolean)
        {
            order.RemoveAll(_ => seen[_] > 1);
        }

        return order.Count == 0 ? Error(FormulaError.Calc) : lines.Take(order);
    }

    // Rows for columns. In an ordinary formula a range is one value here, the one in the formula's own row.
    static FormulaValue Transpose(FunctionArguments args)
    {
        var value = args.Operand(0);
        if (!value.IsArray)
        {
            return value;
        }

        var values = value.Array;
        var result = new FormulaValue[values.GetLength(1), values.GetLength(0)];
        for (var r = 0; r < values.GetLength(0); r++)
        {
            for (var c = 0; c < values.GetLength(1); c++)
            {
                result[c, r] = values[r, c];
            }
        }

        return FormulaValue.FromArray(result);
    }
}
