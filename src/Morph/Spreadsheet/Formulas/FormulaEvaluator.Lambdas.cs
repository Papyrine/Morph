using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;

// The names that LET and LAMBDA give, and the functions that a LAMBDA makes.
sealed partial class FormulaEvaluator
{
    // The names given around the part being worked out.
    FormulaScope? scope;

    // What a LET or a LAMBDA around has given a name; null where none has given it.
    FormulaScope? Given(string name) =>
        scope?.Find(FormulaText.WithoutPrefix(name));

    /// <summary>Whether something is the name of what a LAMBDA was asked without.</summary>
    public bool IsOmitted(FormulaNode node) =>
        node is NameNode {Sheet: null} name &&
        Given(name.Name) is {IsOmitted: true};

    /// <summary>Works something out where no name around is known, as what INDIRECT reads is.</summary>
    public FormulaValue EvaluateAlone(FormulaNode node)
    {
        var around = scope;
        scope = null;
        try
        {
            return Evaluate(node);
        }
        finally
        {
            scope = around;
        }
    }

    /// <summary>LET(x,A1,y,x*2,x+y): each name is known to all that comes after it, and the last is the answer.</summary>
    public FormulaValue Let(FunctionArguments args)
    {
        if (args.Count % 2 == 0)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        var around = scope;
        try
        {
            for (var index = 0; index < args.Count - 1; index += 2)
            {
                if (args.Node(index) is not NameNode {Sheet: null} name)
                {
                    return FormulaValue.FromError(FormulaError.Name);
                }

                scope = new(FormulaText.WithoutPrefix(name.Name), args.Raw(index + 1), false, scope);
            }

            return args.Raw(args.Count - 1);
        }
        finally
        {
            scope = around;
        }
    }

    /// <summary>LAMBDA(x,[y],x+1): a function of the names before the last, which is worked out when it is asked.</summary>
    public FormulaValue Lambda(FunctionArguments args)
    {
        var parameters = new List<(string, bool)>();
        for (var index = 0; index < args.Count - 1; index++)
        {
            if (FormulaText.Parameter(args.Node(index)) is not { } parameter)
            {
                return FormulaValue.FromError(FormulaError.Value);
            }

            parameters.Add(parameter);
        }

        return FormulaValue.FromLambda(new(parameters, args.Node(args.Count - 1), scope, names));
    }

    // A function asked where it stands: LAMBDA(x,x+1)(5), or the f(4) of a LET that gives it.
    FormulaValue Invoke(FormulaValue function, IReadOnlyList<FormulaNode> arguments)
    {
        if (function.IsError)
        {
            return function;
        }

        if (function.Lambda is not { } lambda)
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        var values = new FormulaValue?[arguments.Count];
        using (Enter(IsArrayFormula ? ArrayWork.All : ArrayWork.None))
        {
            for (var index = 0; index < values.Length; index++)
            {
                if (arguments[index] is MissingNode)
                {
                    continue;
                }

                var value = Evaluate(arguments[index]);
                values[index] = value.IsReferences && !Spills ? value.Array[0, 0] : value;
            }
        }

        return Invoke(lambda, values);
    }

    /// <summary>What a function comes to for some values, null for one that it is asked without.</summary>
    public FormulaValue Invoke(FormulaLambda lambda, params FormulaValue?[] values)
    {
        if (!lambda.Takes(values.Length))
        {
            return FormulaValue.FromError(FormulaError.Value);
        }

        if (TooDeep)
        {
            return FormulaValue.FromError(FormulaError.Number);
        }

        if (!Book.EnterLambda(out var noRoom))
        {
            // Excel's value is kept where there is no room to go as deep as it does.
            Unsupported |= noRoom;
            TooDeep = !noRoom;
            return FormulaValue.FromError(FormulaError.Number);
        }

        try
        {
            return RuntimeHelpers.TryEnsureSufficientExecutionStack() ? Ask(lambda, values) : AskElsewhere(lambda, values);
        }
        finally
        {
            Book.LeaveLambda();
        }
    }

    // On a thread of its own, with room for the rest of a LAMBDA that asks itself some thousands deep.
    FormulaValue AskElsewhere(FormulaLambda lambda, FormulaValue?[] values)
    {
        var result = FormulaValue.Blank;
        ExceptionDispatchInfo? failure = null;
        var thread = new Thread(
            () =>
            {
                try
                {
                    result = Ask(lambda, values);
                }
                catch (Exception exception)
                {
                    failure = ExceptionDispatchInfo.Capture(exception);
                }
            },
            stackSize);
        thread.Start();
        thread.Join();
        failure?.Throw();
        return result;
    }

    const int stackSize = 64 * 1024 * 1024;

    FormulaValue Ask(FormulaLambda lambda, FormulaValue?[] values)
    {
        var around = scope;
        var within = names;
        try
        {
            if (lambda.Function is { } function)
            {
                return Call(new(function, [.. values.Select(_ => _ is { } value ? new ValueNode(value) : (FormulaNode) MissingNode.Instance)]));
            }

            scope = lambda.Around;
            names = lambda.Names;
            for (var index = 0; index < lambda.Parameters.Count; index++)
            {
                var value = index < values.Length ? values[index] : null;
                scope = new(lambda.Parameters[index].Name, value ?? FormulaValue.Blank, value == null, scope);
            }

            using (Enter(IsArrayFormula ? ArrayWork.All : ArrayWork.None))
            {
                return Evaluate(lambda.Body);
            }
        }
        finally
        {
            scope = around;
            names = within;
        }
    }

    // The function of a name that is none of the engine's: one that a LET gives, or a defined name that is a LAMBDA.
    FormulaValue? Function(string name)
    {
        if (Given(name) is { } given)
        {
            return given.Value;
        }

        return Book.Name(Sheet, name) == null ? null : Name(new(null, name));
    }

    // A function given by its name: the SUM of BYROW(A1:B5,SUM).
    static FormulaValue? FunctionGiven(string name)
    {
        var bare = FormulaText.WithoutPrefix(name).ToUpperInvariant();
        return FormulaFunctions.TryGet(bare, out _) || ExcelFunction.Find(bare) != null
            ? FormulaValue.FromLambda(new(bare))
            : null;
    }
}
