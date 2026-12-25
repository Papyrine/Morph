/// <summary>A name that a LET or a LAMBDA has given a value, and those given around it.</summary>
/// <param name="name">The name, without the prefix that a file has it with.</param>
/// <param name="value">What it is.</param>
/// <param name="isOmitted">Whether it is of a LAMBDA that was asked without it, which ISOMITTED tells from a blank.</param>
/// <param name="around">The names around it, one of which it can hide.</param>
sealed class FormulaScope(string name, FormulaValue value, bool isOmitted, FormulaScope? around)
{
    public FormulaValue Value { get; } = value;

    public bool IsOmitted { get; } = isOmitted;

    /// <summary>The nearest of a name, whatever its case.</summary>
    public FormulaScope? Find(string wanted)
    {
        for (var scope = this; scope != null; scope = scope.Around)
        {
            if (string.Equals(scope.Name, wanted, StringComparison.OrdinalIgnoreCase))
            {
                return scope;
            }
        }

        return null;
    }

    string Name { get; } = name;

    FormulaScope? Around { get; } = around;
}
