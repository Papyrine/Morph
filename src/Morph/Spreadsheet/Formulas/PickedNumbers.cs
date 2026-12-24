/// <summary>
/// Some numbers in the order they are read, or the first error among them, with what functions have made of
/// them (<see cref="PickedValues.Numbers"/>).
/// </summary>
sealed class PickedNumbers(double[] numbers, FormulaError? error)
{
    readonly Dictionary<Summarise, FormulaValue> summaries = [];

    public FormulaError? Error { get; } = error;

    public int Count => numbers.Length;

    /// <summary>The same in order of size.</summary>
    [field: AllowNull]
    public double[] Sorted
    {
        get
        {
            if (field == null)
            {
                field = [.. numbers];
                Array.Sort(field);
            }

            return field;
        }
    }

    public FormulaValue Summary(Summarise summarise, bool inOrder)
    {
        if (!summaries.TryGetValue(summarise, out var known))
        {
            summaries[summarise] = known = summarise(inOrder ? Sorted : numbers);
        }

        return known;
    }
}
