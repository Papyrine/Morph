/// <summary>What the formulas of a <see cref="RandomWorkbook"/> may be.</summary>
public enum RandomWorkbookKind
{
    /// <summary>Of every sort, and none of them reads itself.</summary>
    Straight,

    /// <summary>Of every sort, and they may read themselves.</summary>
    Circular,

    /// <summary>All asking for more or less than what is in their own row, over rows enough to be put in order.</summary>
    Ordered
}
