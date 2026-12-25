/// <summary>
/// One of the engine's functions: how many arguments it takes and of which kind (<see cref="ArgumentKind"/>),
/// and whether it is volatile (worked out afresh whenever anything is, as TODAY is).
/// </summary>
sealed record FormulaFunction(string Name, int Least, int Most, Func<FunctionArguments, FormulaValue> Invoke)
{
    public bool Volatile { get; init; }

    /// <summary>The kind of an argument by its place, counted from 0. All are taken whole where nothing is said.</summary>
    public Func<int, ArgumentKind>? Kinds { get; init; }

    /// <summary>Whether it answers with a reference that it makes, as OFFSET does, and with several where it is asked for several.</summary>
    public bool MakesReferences { get; init; }

    /// <summary>
    /// Whether what it answers can be a range, as IF's can: in an ordinary formula an operator then takes the
    /// first value of an array it answers with, so <c>SUM(IF({TRUE,FALSE},1,2)+0)</c> is 1.
    /// </summary>
    public bool Picks { get; init; }

    /// <summary>
    /// What it makes of a number, no number standing for <c>#NUM!</c>, where that is all it does: an array of them then
    /// needs no value for each (<see cref="ProductNumbers"/>).
    /// </summary>
    public Func<double, double>? OfNumber { get; init; }

    /// <summary>The same of two numbers, where both are given.</summary>
    public Func<double, double, FormulaValue>? OfNumbers { get; init; }

    /// <summary>Whether what it makes of some arguments is one of those.</summary>
    public bool IsOfNumbers(IReadOnlyList<FormulaNode> arguments) =>
        arguments.Count == (OfNumber != null ? 1 : OfNumbers != null ? 2 : -1) &&
        !arguments.Any(_ => _ is MissingNode);

    public ArgumentKind Kind(int index) => Kinds?.Invoke(index) ?? ArgumentKind.Whole;
}
