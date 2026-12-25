static partial class FormulaFunctions
{
    static void RegisterLogical(Action<FormulaFunction> add)
    {
        var each = Each(add);
        add(Picking(new("IF", 1, 3, If)));
        add(Taking(new("IFS", 2, 254, Ifs), ArgumentKind.Chosen));
        add(Picking(new("IFERROR", 2, 2, _ => Catch(_, null))));
        add(Picking(new("IFNA", 2, 2, _ => Catch(_, FormulaError.NotAvailable))));
        add(new("AND", 1, 255, _ => Logic(_, LogicKind.And)));
        add(new("OR", 1, 255, _ => Logic(_, LogicKind.Or)));
        add(new("XOR", 1, 255, _ => Logic(_, LogicKind.Xor)));
        each(new("NOT", 1, 1, Not));
        add(new("TRUE", 0, 0, _ => FormulaValue.True));
        add(new("FALSE", 0, 0, _ => FormulaValue.False));
        add(Taking(new("SWITCH", 3, 254, Switch), ArgumentKind.Chosen));
    }

    static FormulaFunction Picking(FormulaFunction function) =>
        Taking(function, ArgumentKind.Chosen) with {Picks = true};

    static void RegisterInformation(Action<FormulaFunction> add)
    {
        var each = Each(add);
        each(new("ISBLANK", 1, 1, _ => Is(_, IsBlank)));
        each(new("ISNUMBER", 1, 1, _ => Is(_, IsNumber)));
        each(new("ISTEXT", 1, 1, _ => Is(_, IsText)));
        each(new("ISNONTEXT", 1, 1, _ => Is(_, IsNonText)));
        each(new("ISLOGICAL", 1, 1, _ => Is(_, IsLogical)));
        each(new("ISERROR", 1, 1, _ => Is(_, IsError)));
        each(new("ISERR", 1, 1, _ => Is(_, IsErr)));
        each(new("ISNA", 1, 1, _ => Is(_, IsNotAvailable)));
        add(Taking(new("ISEVEN", 1, 1, _ => Parity(_, 0)), ArgumentKind.EachOfArray));
        add(Taking(new("ISODD", 1, 1, _ => Parity(_, 1)), ArgumentKind.EachOfArray));
        add(Taking(new("ISREF", 1, 1, _ => FormulaValue.FromBoolean(_.Raw(0) is {IsReference: true} or {IsReferences: true})), ArgumentKind.Chosen));
        add(Taking(new("ISFORMULA", 1, 1, IsFormula), ArgumentKind.Chosen));
        add(new("NA", 0, 0, _ => Error(FormulaError.NotAvailable)));
        each(new("ERROR.TYPE", 1, 1, ErrorType));
        add(Taking(new("N", 1, 1, ToN), ArgumentKind.FirstCell));
        add(Taking(new("T", 1, 1, ToT), ArgumentKind.FirstCell));
        add(new("TYPE", 1, 1, TypeOf));
    }

    // IF's result is the branch as it evaluated, a reference staying one, so SUM(IF(x, A1:A3, B1:B3)) sums
    // the range it picked.
    static FormulaValue If(FunctionArguments args)
    {
        // Over an array of conditions, value by value: each picks from its own place in the branches.
        var conditions = args.Operand(0);
        if (conditions.IsArray ||
            IsList(args))
        {
            return Picked(
                args,
                FormulaEvaluator.Map(
                    conditions,
                    _ =>
                    {
                        var truth = FormulaCoercion.ToBoolean(_);
                        return truth.IsError ? truth : Number(truth.Boolean ? 1 : 2);
                    }));
        }

        var condition = FormulaCoercion.ToBoolean(conditions);
        if (condition.IsError)
        {
            return condition;
        }

        var branch = 2;
        if (condition.Boolean)
        {
            branch = 1;
        }

        if (branch >= args.Count)
        {
            return FormulaValue.FromBoolean(condition.Boolean);
        }

        // IF(TRUE,,1): an argument written but left empty is 0.
        if (args.IsMissing(branch))
        {
            return Number(0);
        }

        return args.Raw(branch);
    }

    // Whether what IF or CHOOSE goes by is written as an array, if only of one: IF({1},A1:A9) is an array of the cells
    // where IF(1,A1:A9) is the range.
    static bool IsList(FunctionArguments args) =>
        args.Node(0) is ArrayNode;

    // What each of several values picks: the arguments of those numbers, or an error. Each is taken from its own
    // place in the argument it picks, a single row, column or value standing for every place, and there are as many
    // places as the largest has: CHOOSE({1,2},D1:D5,E1:E5) is a table of the two columns.
    static FormulaValue Picked(FunctionArguments args, FormulaValue picks)
    {
        if (!picks.IsArray)
        {
            return picks.IsError ? picks : Branch(args, (int) picks.Number);
        }

        var branches = new FormulaValue?[args.Count + 1];
        var rows = picks.Array.GetLength(0);
        var columns = picks.Array.GetLength(1);
        foreach (var pick in picks.Array)
        {
            if (pick.IsError ||
                branches[(int) pick.Number] != null)
            {
                continue;
            }

            var branch = Branch(args, (int) pick.Number);
            branches[(int) pick.Number] = branch;
            if (branch.IsArray)
            {
                rows = Math.Max(rows, branch.Array.GetLength(0));
                columns = Math.Max(columns, branch.Array.GetLength(1));
            }
        }

        var result = new FormulaValue[rows, columns];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var pick = Stretched(picks, r, c);
                result[r, c] = pick.IsError ? pick : Stretched(branches[(int) pick.Number]!.Value, r, c);
            }
        }

        return FormulaValue.FromArray(result);
    }

    // An argument that is picked from, as an array or a value: a left-out else is FALSE, and one that is written but
    // left empty 0.
    static FormulaValue Branch(FunctionArguments args, int index)
    {
        if (index >= args.Count)
        {
            return FormulaValue.False;
        }

        if (args.IsMissing(index))
        {
            return Number(0);
        }

        var branch = args.Raw(index);
        if (branch.IsReferences)
        {
            return args.Evaluator.Read(branch);
        }

        return branch.IsReference ? FormulaValue.FromArray(args.Evaluator.Values(branch.Area)) : branch;
    }

    static FormulaValue Stretched(FormulaValue value, int r, int c)
    {
        if (!value.IsArray)
        {
            return value;
        }

        var values = value.Array;
        var row = values.GetLength(0) == 1 ? 0 : r;
        var column = values.GetLength(1) == 1 ? 0 : c;
        if (row >= values.GetLength(0) ||
            column >= values.GetLength(1))
        {
            return FormulaValue.FromError(FormulaError.NotAvailable);
        }

        return values[row, column];
    }

    static FormulaValue Ifs(FunctionArguments args)
    {
        if (args.Count % 2 != 0)
        {
            return Error(FormulaError.Value);
        }

        for (var index = 0; index < args.Count; index += 2)
        {
            var conditions = args.Operand(index);
            if (conditions.IsArray)
            {
                return Picked(args, Firsts(args, conditions, index, true, FormulaCoercion.ToBoolean));
            }

            var condition = FormulaCoercion.ToBoolean(conditions);
            if (condition.IsError)
            {
                return condition;
            }

            if (condition.Boolean)
            {
                return args.Raw(index + 1);
            }
        }

        return Error(FormulaError.NotAvailable);
    }

    // Which argument IFS or SWITCH picks in each place, from one of the arguments it goes by on: the one after the
    // first that holds there, or where none does what it falls back on.
    static FormulaValue Firsts(FunctionArguments args, FormulaValue given, int from, bool isIfs, Func<FormulaValue, FormulaValue> holds)
    {
        var tested = new List<(int Pick, FormulaValue Values)>();
        var rows = given.IsArray ? given.Array.GetLength(0) : 1;
        var columns = given.IsArray ? given.Array.GetLength(1) : 1;
        var index = from;
        for (; index + 1 < args.Count; index += 2)
        {
            var values = args.Operand(index);
            tested.Add((index + 1, values));
            if (values.IsArray)
            {
                rows = Math.Max(rows, values.Array.GetLength(0));
                columns = Math.Max(columns, values.Array.GetLength(1));
            }
        }

        var otherwise = !isIfs && index < args.Count ? Number(index) : Error(FormulaError.NotAvailable);
        var picks = new FormulaValue[rows, columns];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                picks[r, c] = otherwise;
                foreach (var (pick, values) in tested)
                {
                    var truth = isIfs ? holds(Stretched(values, r, c)) : Same(Stretched(given, r, c), Stretched(values, r, c));
                    if (truth.IsError ||
                        truth.Boolean)
                    {
                        picks[r, c] = truth.IsError ? truth : Number(pick);
                        break;
                    }
                }
            }
        }

        return FormulaValue.FromArray(picks);
    }

    // IFERROR and IFNA. Over an array they go value by value, in as many places as it and what is given for an error
    // have between them, and past its end is an error. In an ordinary formula each of the two is its first.
    static FormulaValue Catch(FunctionArguments args, FormulaError? only)
    {
        var value = args.Operand(0);
        if (args.IsOrdinary)
        {
            if (value.IsArray)
            {
                value = args.Evaluator.Scalar(value);
            }

            return IsCaught(value, only) ? args.Scalar(1) : value;
        }

        if (!value.IsArray)
        {
            return IsCaught(value, only) ? Branch(args, 1) : value;
        }

        FormulaValue? given = null;
        var (rows, columns) = Size(args.Evaluator, value);
        if (FormulaEvaluator.CanBeArray(args.Node(1)))
        {
            given = Branch(args, 1);
            var (givenRows, givenColumns) = Size(args.Evaluator, given.Value);
            rows = Math.Max(rows, givenRows);
            columns = Math.Max(columns, givenColumns);
        }

        var result = new FormulaValue[rows, columns];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var each = Stretched(value, r, c);
                result[r, c] = IsCaught(each, only) ? Stretched(given ??= Branch(args, 1), r, c) : each;
            }
        }

        return FormulaValue.FromArray(result);
    }

    static bool IsCaught(FormulaValue value, FormulaError? only) =>
        value.IsError &&
        (only == null || value.Error == only);

    enum LogicKind
    {
        And,
        Or,
        Xor
    }

    // In ranges only the logicals and the numbers count; typed in, text that is not TRUE or FALSE is
    // #VALUE!; with nothing logical at all the result is #VALUE! too.
    static FormulaValue Logic(FunctionArguments args, LogicKind kind)
    {
        var seen = false;
        var all = true;
        var any = false;
        var odd = false;
        for (var index = 0; index < args.Count; index++)
        {
            var raw = args.Raw(index);
            IEnumerable<FormulaValue> values;
            if (raw.IsReference)
            {
                values = args.Evaluator.Cells(raw.Area)
                    .Select(_ => _.Value)
                    .Where(_ => _.IsBoolean || _.IsNumber || _.IsError);
            }
            else if (raw.IsArray)
            {
                values = raw.Array.Cast<FormulaValue>().Where(_ => _.IsBoolean || _.IsNumber || _.IsError);
            }
            else
            {
                values = [FormulaCoercion.ToBoolean(raw)];
            }

            foreach (var value in values)
            {
                if (value.IsError)
                {
                    return value;
                }

                seen = true;
                var truth = value.Number != 0;
                all &= truth;
                any |= truth;
                odd ^= truth;
            }
        }

        if (!seen)
        {
            return Error(FormulaError.Value);
        }

        return kind switch
        {
            LogicKind.And => FormulaValue.FromBoolean(all),
            LogicKind.Or => FormulaValue.FromBoolean(any),
            _ => FormulaValue.FromBoolean(odd)
        };
    }

    static FormulaValue Not(FunctionArguments args)
    {
        var truth = args.Boolean(0);
        if (truth.IsError)
        {
            return truth;
        }

        return FormulaValue.FromBoolean(!truth.Boolean);
    }

    static FormulaValue Switch(FunctionArguments args)
    {
        // One left empty is a 0, on either side.
        FormulaValue Compared(int index) =>
            args.IsMissing(index) ? Number(0) : args.Operand(index);

        var value = Compared(0);
        if (value.IsArray)
        {
            return Picked(args, Firsts(args, value, 1, false, FormulaCoercion.ToBoolean));
        }

        if (value.IsError)
        {
            return value;
        }

        var index = 1;
        for (; index + 1 < args.Count; index += 2)
        {
            var candidate = Compared(index);
            if (candidate.IsArray)
            {
                return Picked(args, Firsts(args, value, index, false, FormulaCoercion.ToBoolean));
            }

            var same = Same(value, candidate);
            if (same.IsError)
            {
                return same;
            }

            if (same.Boolean)
            {
                return args.Raw(index + 1);
            }
        }

        if (index < args.Count)
        {
            return args.Raw(index);
        }

        return Error(FormulaError.NotAvailable);
    }

    // Whether SWITCH takes one value for another, an error in either being the answer.
    static FormulaValue Same(FormulaValue value, FormulaValue candidate)
    {
        if (value.IsError)
        {
            return value;
        }

        if (candidate.IsError)
        {
            return candidate;
        }

        return FormulaValue.FromBoolean(candidate.Kind == value.Kind && FormulaCoercion.Compare(candidate, value) == 0);
    }

    // The IS functions read a cell as it is: ISBLANK of a formula's "" is FALSE.
    static FormulaValue Is(FunctionArguments args, Func<FormulaValue, bool> test) =>
        FormulaValue.FromBoolean(test(args.Scalar(0)));

    static bool IsBlank(FormulaValue value) => value.IsBlank;

    static bool IsNumber(FormulaValue value) => value.IsNumber;

    static bool IsText(FormulaValue value) => value.IsText;

    static bool IsNonText(FormulaValue value) => !value.IsText;

    static bool IsLogical(FormulaValue value) => value.IsBoolean;

    static bool IsError(FormulaValue value) => value.IsError;

    static bool IsErr(FormulaValue value) =>
        value.IsError &&
        value.Error != FormulaError.NotAvailable;

    static bool IsNotAvailable(FormulaValue value) =>
        value is {IsError: true, Error: FormulaError.NotAvailable};

    static FormulaValue Parity(FunctionArguments args, int remainder)
    {
        var number = args.Number(0);
        if (number.IsError)
        {
            return number;
        }

        var whole = Math.Abs(Math.Truncate(number.Number));
        return FormulaValue.FromBoolean(whole % 2 == remainder);
    }

    static FormulaValue IsFormula(FunctionArguments args)
    {
        if (args.Area(0) is not { } area)
        {
            return Error(FormulaError.Value);
        }

        var book = args.Evaluator.Book;
        return Positions(args, area, area.Rows, area.Columns, (row, column) => FormulaValue.FromBoolean(book.Cell(area.Sheet, row, column)?.HasFormula == true));
    }

    static FormulaValue ErrorType(FunctionArguments args)
    {
        var value = args.Scalar(0);
        if (!value.IsError)
        {
            return Error(FormulaError.NotAvailable);
        }

        return Number(FormulaErrors.Number(value.Error));
    }

    static FormulaValue ToN(FunctionArguments args)
    {
        var value = args.Scalar(0);
        if (value.IsNumber ||
            value.IsError)
        {
            return value;
        }

        if (value.IsBoolean)
        {
            return Number(value.Number);
        }

        return Number(0);
    }

    static FormulaValue ToT(FunctionArguments args)
    {
        var value = args.Scalar(0);
        if (value.IsText ||
            value.IsError)
        {
            return value;
        }

        return FormulaValue.EmptyText;
    }

    static FormulaValue TypeOf(FunctionArguments args)
    {
        var value = args.Operand(0);
        return Number(value.Kind switch
        {
            FormulaValueKind.Text => 2,
            FormulaValueKind.Boolean => 4,
            FormulaValueKind.Error => 16,
            FormulaValueKind.Array => 64,
            FormulaValueKind.Lambda => 128,
            _ => 1
        });
    }
}
