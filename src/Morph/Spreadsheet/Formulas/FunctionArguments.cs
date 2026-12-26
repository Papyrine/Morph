/// <summary>
/// A function's arguments, evaluated only when the function asks for one — IF and IFERROR need only
/// some of theirs, and an argument they never read can neither fail nor make the result volatile —
/// and evaluated once however often it is asked for. One that takes a single value is evaluated ahead where it
/// could come to an array, and the function then works the array's values one by one
/// (<see cref="FormulaEvaluator.Stretch"/>).
/// </summary>
sealed class FunctionArguments(FormulaEvaluator evaluator, IReadOnlyList<FormulaNode> nodes, FormulaFunction function)
{
    readonly FormulaValue?[] values = new FormulaValue?[nodes.Count];

    // The arguments that call for a function the engine has not got. One is evaluated once, by whatever reads it
    // first, and that may give up on the formula.
    HashSet<int>? unsupported;

    // How far ranges are worked cell by cell around the function, which says how far they are in its arguments.
    readonly ArrayWork around = evaluator.Work;

    public FormulaEvaluator Evaluator { get; } = evaluator;

    /// <summary>The workbook's date system, which a serial argument is read by.</summary>
    public DateSystem DateSystem => Evaluator.Book.DateSystem;

    /// <summary>What a date written as text is read by.</summary>
    public DateReading DateReading => Evaluator.Book.DateReading;

    public int Count => nodes.Count;

    /// <summary>Whether the function stands where nothing is worked cell by cell.</summary>
    public bool IsOrdinary => around == ArrayWork.None;

    public FormulaNode Node(int index) => nodes[index];

    /// <summary>Whether the argument was left out, or not given at all.</summary>
    public bool IsMissing(int index) =>
        index >= nodes.Count ||
        nodes[index] is MissingNode;

    /// <summary>Works ranges cell by cell as far as they are in an argument, until what is given back is disposed of.</summary>
    public FormulaEvaluator.Within Within(int index) =>
        Evaluator.Enter(Evaluator.WorkIn(function, function.Kind(index), around));

    /// <summary>
    /// The argument as it evaluated, with <c>{TRUE}</c> an array still: the functions that go through numbers leave out
    /// what is no number in an array, and read a value given by itself as one.
    /// </summary>
    public FormulaValue Whole(int index) =>
        index < nodes.Count &&
        nodes[index] is ArrayNode array
            ? FormulaValue.FromWhole(array.Values)
            : Raw(index);

    /// <summary>The argument as it evaluated: a reference stays a reference.</summary>
    public FormulaValue Raw(int index)
    {
        if (index >= nodes.Count)
        {
            return FormulaValue.Blank;
        }

        if (values[index] is { } known)
        {
            Evaluator.Unsupported |= unsupported?.Contains(index) == true;
            return known;
        }

        FormulaValue value;
        var before = Evaluator.Unsupported;
        Evaluator.Unsupported = false;
        using (Within(index))
        {
            value = Evaluator.Evaluate(nodes[index]);
        }

        if (Evaluator.Unsupported)
        {
            (unsupported ??= []).Add(index);
        }

        Evaluator.Unsupported |= before;
        if (value.IsReferences)
        {
            if (function.Kind(index) == ArgumentKind.Whole)
            {
                value = Evaluator.Read(value);
            }
            else if (!Evaluator.Spills &&
                     (function.Picks || function.Kind(index) == ArgumentKind.Chosen))
            {
                value = value.Array[0, 0];
            }
        }

        values[index] = value;
        return value;
    }

    /// <summary>Puts a value in the place of an argument.</summary>
    public void Put(int index, FormulaValue value) =>
        values[index] = value;

    /// <summary>The argument as one value.</summary>
    public FormulaValue Scalar(int index) =>
        Evaluator.Scalar(Raw(index));

    /// <summary>The argument as one value, or as an array where ranges are worked cell by cell in it.</summary>
    public FormulaValue Operand(int index)
    {
        var raw = Raw(index);
        using (Within(index))
        {
            return Evaluator.Operand(nodes[index], raw);
        }
    }

    /// <summary>The argument as a number, or the error that stops it being one.</summary>
    public FormulaValue Number(int index) =>
        FormulaCoercion.ToNumber(Scalar(index), DateReading);

    /// <summary>The argument as a number; a left-out argument is <paramref name="fallback"/>.</summary>
    public FormulaValue Number(int index, double fallback)
    {
        if (IsMissing(index))
        {
            return FormulaValue.FromNumber(fallback);
        }

        return Number(index);
    }

    public FormulaValue Text(int index) =>
        FormulaCoercion.ToText(Scalar(index));

    public FormulaValue Boolean(int index) =>
        FormulaCoercion.ToBoolean(Scalar(index));

    public FormulaValue Boolean(int index, bool fallback)
    {
        if (IsMissing(index))
        {
            return FormulaValue.FromBoolean(fallback);
        }

        return Boolean(index);
    }

    /// <summary>The argument as an array: a range read whole.</summary>
    public FormulaValue[,] Array(int index) =>
        Evaluator.ToArray(Raw(index));

    /// <summary>The argument's area, when it is a reference.</summary>
    public FormulaArea? Area(int index)
    {
        var raw = Raw(index);
        if (raw.IsReference)
        {
            return raw.Area;
        }

        return null;
    }
}
