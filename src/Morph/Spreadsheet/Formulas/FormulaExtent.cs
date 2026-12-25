/// <summary>What a part of a formula can come to, as far as Excel tells from the formula and what it names.</summary>
enum FormulaExtent
{
    One,

    /// <summary>Cells, or a name that is more than one value.</summary>
    Cells,

    /// <summary>The cells, or the list, that a function has picked: INDEX, OFFSET, IF.</summary>
    Picked,

    /// <summary>What a function has made of several, and that no function takes whole: <c>SUM(ROW(A1:A5))</c> takes one.</summary>
    Made,

    /// <summary>A list, as it is written, as a function answers with it, or worked out.</summary>
    List
}
