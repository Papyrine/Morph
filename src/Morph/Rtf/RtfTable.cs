namespace Morph;

/// <summary>A table whose rows are being read.</summary>
sealed class RtfTable
{
    public List<(RtfRow Row, List<string> Cells)> Rows { get; } = [];

    /// <summary>The cells of the row that is yet to end.</summary>
    public List<string> Cells { get; set; } = [];

    /// <summary>The blocks of the cell that is yet to end.</summary>
    public StringBuilder Cell { get; } = new();
}
