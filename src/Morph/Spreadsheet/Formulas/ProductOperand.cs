/// <summary>
/// What a part of a SUMPRODUCT comes to in <see cref="ProductNumbers"/>: one value, cells still to be read,
/// or a number for each of so many rows and columns, row by row. <see cref="Logical"/> ones are 1 for TRUE
/// and 0 for FALSE, which are not numbers until something is done to them.
/// </summary>
readonly record struct ProductOperand(FormulaValue Single, FormulaArea? Area, ReadOnlyMemory<double> Numbers, bool Logical, int Rows, int Columns)
{
    /// <summary>
    /// What some of the numbers are instead, <c>#DIV/0!</c> or <c>#N/A</c>, for which no number stands; null where there
    /// is one for each. What is made of an error by adding, multiplying and the like is the same.
    /// </summary>
    public FormulaError? Error { get; init; }

    public bool IsSingle => Rows == 0;

    public int Count => Rows * Columns;

    public static ProductOperand Of(FormulaValue single) =>
        new(single, null, default, false, 0, 0);

    public static ProductOperand Of(FormulaArea area) =>
        new(default, area, default, false, area.Rows, area.Columns);

    public ProductOperand With(ReadOnlyMemory<double> numbers, bool logical = false) =>
        new(default, null, numbers, logical, Rows, Columns);
}
