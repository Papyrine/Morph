/// <summary>
/// A function made in a formula: a LAMBDA, with the names that were given around it where it was written, or one of the
/// engine's own that is given by its name, as the SUM of <c>BYROW(A1:B5,SUM)</c> is.
/// </summary>
sealed class FormulaLambda
{
    public FormulaLambda(IReadOnlyList<(string Name, bool IsOptional)> parameters, FormulaNode body, FormulaScope? around, int names)
    {
        Parameters = parameters;
        Body = body;
        Around = around;
        Names = names;
    }

    public FormulaLambda(string function) =>
        Function = function;

    /// <summary>The engine's function that it is, null for a LAMBDA.</summary>
    public string? Function { get; }

    public IReadOnlyList<(string Name, bool IsOptional)> Parameters { get; } = [];

    /// <summary>What it works out.</summary>
    public FormulaNode Body { get; } = MissingNode.Instance;

    public FormulaScope? Around { get; }

    /// <summary>How many defined names it was written within.</summary>
    public int Names { get; }

    /// <summary>Whether it can be asked with so many values: all it has a name for, but for those it can do without.</summary>
    public bool Takes(int count)
    {
        if (Function != null)
        {
            return !FormulaFunctions.TryGet(Function, out var function) ||
                   (count >= function.Least && count <= function.Most);
        }

        return count <= Parameters.Count &&
               Parameters.Skip(count).All(_ => _.IsOptional);
    }
}
