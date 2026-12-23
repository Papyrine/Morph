/// <summary>
/// A vertical merge of a table placed row by row, from the row that starts it until its last row is down:
/// its <see cref="Cell"/>, the rows it spans, and the part of it standing on the page being filled. Word
/// breaks a page between a merge's rows as between any others and lets the merged text run on overleaf, so
/// how much of the merge a page holds is known only once the page breaks or the merge ends.
/// <c>Fragmenter</c> draws the part then, on the row it opens in (<see cref="Host"/>).
/// </summary>
sealed class OpenMerge(TableCell cell, int head, int last, int gridColumn)
{
    public TableCell Cell { get; } = cell;

    /// <summary>The row the merge starts in.</summary>
    public int Head { get; } = head;

    /// <summary>The last row it spans.</summary>
    public int Last { get; } = last;

    public int GridColumn { get; } = gridColumn;

    /// <summary>The first of its rows on this page.</summary>
    public int From { get; set; } = head;

    /// <summary>
    /// Whether a page before holds a part of it. The row it starts in may itself be split, so
    /// <see cref="From"/> does not tell.
    /// </summary>
    public bool IsCarriedOn { get; set; }

    /// <summary>
    /// How far into its text this page's part starts; null once a page before has placed the last of it.
    /// </summary>
    public CellSplitPoint? Start { get; set; } = default(CellSplitPoint);

    /// <summary>
    /// The placed row this page's part is drawn with, the first of its rows here, or null while the page
    /// has none of them yet.
    /// </summary>
    public PlacedTableRow? Host { get; set; }

    /// <summary>Where among the host's cells the part belongs, in the row's painting order.</summary>
    public int CellIndex { get; set; }

    public float X { get; set; }

    public float Top { get; set; }

    public float Width { get; set; }
}
