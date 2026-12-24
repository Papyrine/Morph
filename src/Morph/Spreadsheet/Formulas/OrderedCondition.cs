/// <summary>One of the conditions of a formula that <see cref="OrderedConditions"/> answers.</summary>
/// <param name="Area">The cells it is asked of.</param>
/// <param name="Test">How it compares them.</param>
/// <param name="Limit">The value it holds for more or less than, or null when it asks for something else.</param>
/// <param name="Part">The whole of it, as a part of a key.</param>
/// <param name="Holds">Whether it holds for what is in a cell.</param>
/// <param name="Ordered">
/// What a cell is put in order as beside such a limit, or null for one that comes neither before it nor after
/// it: a criterion passes over what is not of its kind, where a comparison takes a blank beside a number for 0.
/// </param>
sealed record OrderedCondition(
    FormulaArea Area,
    CriterionTest Test,
    FormulaValue? Limit,
    OrderedKey.Part Part,
    Func<FormulaValue, bool> Holds,
    Func<FormulaValue, FormulaValue, FormulaValue?> Ordered)
{
    /// <summary>What stands for the places themselves where a condition is of those and not of any cells.</summary>
    public static FormulaArea Places { get; } = new(-1, 0, 0, 0, 0);

    /// <summary>Holds in the first so many places.</summary>
    public static OrderedCondition Before(int places) =>
        new(
            Places,
            CriterionTest.Less,
            FormulaValue.FromNumber(places),
            new("places", Places, Number: places),
            _ => _.Number < places,
            (place, _) => place);

    /// <summary>Whether another holds for more or less than some value in the same cells, one of the same kind.</summary>
    public bool IsOrderOf(OrderedCondition other) =>
        Limit is { } limit &&
        other.Limit is { } otherLimit &&
        limit.Kind == otherLimit.Kind &&
        Area == other.Area;
}
