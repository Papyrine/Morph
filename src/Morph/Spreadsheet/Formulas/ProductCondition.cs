/// <summary>
/// A comparison of cells with one value that a SUMPRODUCT multiplies by, <c>(A2:A9&gt;A2)</c>, the cells on its
/// left whichever side they were written on: 1 in the rows it holds for and 0 in the others. One of the texts in the
/// cells, <c>EXACT(A2:A9,A2)</c> or <c>ISNUMBER(SEARCH(A2,B2:B9))</c>, is another of the kind: it holds or does not.
/// </summary>
/// <param name="Node">The whole of it.</param>
/// <param name="Side">The part of it that is the cells.</param>
/// <param name="Area">Those cells.</param>
/// <param name="Test">How it compares them.</param>
/// <param name="Value">What it compares them with.</param>
/// <param name="Kind">How it is written.</param>
/// <param name="Pattern">What a SEARCH looks for.</param>
readonly record struct ProductCondition(
    FormulaNode Node,
    FormulaNode Side,
    FormulaArea Area,
    CriterionTest Test,
    FormulaValue Value,
    ComparisonKind Kind = ComparisonKind.Operator,
    Regex? Pattern = null)
{
    /// <summary>What it asks, as the name of a part of a key.</summary>
    public string Role =>
        Kind == ComparisonKind.Operator ? Test.ToString() : Kind.ToString();

    /// <summary>Whether it is for its value, and holds for no other.</summary>
    public bool IsEqual =>
        Test == CriterionTest.Equal &&
        Kind is ComparisonKind.Operator or ComparisonKind.Exact;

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
        Kind switch
        {
            ComparisonKind.Exact => FormulaCoercion.ToText(value).Text == Value.Text,
            ComparisonKind.Search => Pattern!.IsMatch(FormulaCoercion.ToText(value).Text),
            ComparisonKind.Find => FormulaCoercion.ToText(value).Text.Contains(Value.Text, StringComparison.Ordinal),
            _ => FormulaCriterion.Holds(Test, FormulaCoercion.Compare(value, Value))
        };
}
