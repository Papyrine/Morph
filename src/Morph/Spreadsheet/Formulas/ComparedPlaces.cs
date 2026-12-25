/// <summary>
/// Looks for a 1 or a TRUE in what comparisons make in an array formula,
/// <c>{=MATCH(1,(A2:A9=A2)*(B2:B9=B2),0)}</c>, which is for the first row where they all hold
/// (<see cref="Comparisons"/>). The array is not made.
/// </summary>
static class ComparedPlaces
{
    /// <summary>
    /// The comparisons down some rows that have to hold; null where something else is looked for or in, or not
    /// all of it has been worked out.
    /// </summary>
    public static Comparisons? Read(FormulaEvaluator evaluator, FormulaNode node, FormulaValue wanted)
    {
        if (!evaluator.ArrayMode ||
            !evaluator.Book.Remembers ||
            !(ProductNumbers.IsOperation(node) || node is CallNode) ||
            wanted is not ({IsNumber: true, Number: 1} or {IsBoolean: true, Boolean: true}) ||
            !evaluator.IsSettled(node))
        {
            return null;
        }

        using var numbers = new ProductNumbers(evaluator);
        var comparisons = new Comparisons(evaluator, numbers);
        var isRead = wanted.IsNumber ? Read(comparisons, node, false) : comparisons.TryRead(node);
        return isRead &&
               comparisons.All[0].Area.Columns == 1 &&
               comparisons.AreAlike(comparisons.All[0].Area)
            ? comparisons
            : null;
    }

    /// <summary>The first place where they all hold, counted from 0, or the last; -1 when there is none.</summary>
    public static int Find(FormulaEvaluator evaluator, Comparisons comparisons, bool last)
    {
        if (comparisons.Fewest(0, comparisons.Size.Rows, out var count) >= 0 &&
            count <= RangeRun.Short)
        {
            return comparisons.First(last);
        }

        return evaluator.Book.Memory.Place(new([new(last ? "last" : "first"), .. comparisons.Key(false)]), () => comparisons.First(last));
    }

    // Some comparisons multiplied, or one with something done to it that makes it a number.
    static bool Read(Comparisons comparisons, FormulaNode node, bool isNumber) =>
        node switch
        {
            BinaryNode {Operator: "*"} times => Read(comparisons, times.Left, true) && Read(comparisons, times.Right, true),
            UnaryNode {Operator: "-", Operand: UnaryNode {Operator: "-"} minus} => Read(comparisons, minus.Operand, true),
            _ => isNumber && comparisons.TryRead(node)
        };
}
