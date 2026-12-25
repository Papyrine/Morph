/// <summary>How a condition that a formula multiplies by or picks its rows with is written (<see cref="ProductCondition"/>).</summary>
enum ComparisonKind
{
    /// <summary>With an operator, <c>A2:A9&gt;A2</c>.</summary>
    Operator,

    /// <summary>With <c>EXACT(A2:A9,A2)</c>, which goes by case.</summary>
    Exact,

    /// <summary>With <c>ISNUMBER(SEARCH(A2,B2:B9))</c>, for a text with another in it, wildcards and all.</summary>
    Search,

    /// <summary>With <c>ISNUMBER(FIND(A2,B2:B9))</c>, the same letter by letter.</summary>
    Find
}
