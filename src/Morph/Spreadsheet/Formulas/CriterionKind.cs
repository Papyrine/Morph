/// <summary>What a <see cref="FormulaCriterion"/> asks for.</summary>
enum CriterionKind
{
    Number,
    Boolean,
    Error,
    Text,

    /// <summary>Text with wildcards.</summary>
    Pattern,

    /// <summary>A cell with nothing in it: <c>=</c> or <c>&lt;&gt;</c> with nothing after.</summary>
    Blank,

    /// <summary>A cell with nothing in it, or with empty text: an empty criterion.</summary>
    Empty,

    /// <summary>What no cell is: an order with nothing to come before or after, <c>&gt;</c>.</summary>
    Nothing
}
