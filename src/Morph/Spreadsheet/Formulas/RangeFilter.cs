/// <summary>Which cells of a range are left out of it.</summary>
enum RangeFilter : byte
{
    None,

    /// <summary>The cells that are subtotals themselves, as SUBTOTAL's codes 1 to 11 leave them out.</summary>
    Subtotals,

    /// <summary>Those and the cells in hidden rows, as its codes 101 to 111 do.</summary>
    SubtotalsAndHidden
}
