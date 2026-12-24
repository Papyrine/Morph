/// <summary>
/// A comparison of cells with one value that a SUMPRODUCT multiplies by, <c>(A2:A9&gt;A2)</c>, the cells on its
/// left whichever side they were written on: 1 in the rows it holds for and 0 in the others.
/// </summary>
readonly record struct ProductCondition(FormulaNode Node, FormulaArea Area, CriterionTest Test, FormulaValue Value)
{
    /// <summary>What an operator asks for, or null when it does not compare.</summary>
    public static CriterionTest? TestOf(string op) =>
        op switch
        {
            "=" => CriterionTest.Equal,
            "<>" => CriterionTest.NotEqual,
            "<" => CriterionTest.Less,
            "<=" => CriterionTest.LessOrEqual,
            ">" => CriterionTest.Greater,
            ">=" => CriterionTest.GreaterOrEqual,
            _ => null
        };

    /// <summary>What it asks for with its two sides the other way round.</summary>
    public static CriterionTest Turned(CriterionTest test) =>
        test switch
        {
            CriterionTest.Less => CriterionTest.Greater,
            CriterionTest.LessOrEqual => CriterionTest.GreaterOrEqual,
            CriterionTest.Greater => CriterionTest.Less,
            CriterionTest.GreaterOrEqual => CriterionTest.LessOrEqual,
            _ => test
        };

    public bool Holds(FormulaValue value) =>
        FormulaCriterion.Holds(Test, FormulaCoercion.Compare(value, Value));
}
