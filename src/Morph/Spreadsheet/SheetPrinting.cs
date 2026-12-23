/// <summary>What a sheet's page setup asks of the grid of one of its printed ranges (<see cref="SheetGridBuilder.Build"/>).</summary>
sealed record SheetPrinting(double Scale)
{
    /// <summary>The rows printed at the top of each page (<c>_xlnm.Print_Titles</c>), in the range or not.</summary>
    public (int First, int Last)? TitleRows { get; init; }

    /// <summary>
    /// Those of <see cref="TitleRows"/> above the range, which head its first page too: Excel prints the
    /// title rows on every page that comes after them.
    /// </summary>
    public IReadOnlyList<int> RowsAbove { get; init; } = [];

    /// <summary>The rows a page break put in by hand comes before (<see cref="ManualBreaks"/>).</summary>
    public IReadOnlySet<int> PageStarts { get; init; } = new HashSet<int>();

    /// <summary>Whether the range stands midway between the side margins (<c>printOptions/@horizontalCentered</c>).</summary>
    public bool Centered { get; init; }
}
