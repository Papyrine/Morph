/// <summary>
/// Cell-level formatting from a single conditional region of a table style
/// (a <c>w:tblStylePr</c> block): borders, cell shading, and the region's run properties.
/// <see cref="RunColorHex"/> is the colour out of <see cref="RunProperties"/>, kept as its own
/// member because the colour cascade runs as a post-pass over already-parsed cell content while
/// the rest of the run properties are layered during run resolution. Of its paragraph properties only
/// the alignment is read.
/// </summary>
sealed record ConditionalFormat(
    CellBorders? Borders,
    string? BackgroundColorHex,
    string? RunColorHex,
    DeclaredRunProperties? RunProperties = null,
    TextAlignment? Alignment = null);

/// <summary>
/// Captures the fields Morph cascades through a table style — whole-table defaults plus each
/// <c>w:tblStylePr</c> conditional region. The style's own paragraph properties are read apart
/// (<see cref="StyleParagraphSpacing"/>).
/// <see cref="CannotSplit"/> is the style's own <c>w:trPr/w:cantSplit</c>, which reaches every row
/// that does not declare its own. <see cref="CellMargin"/> is the style's whole-table
/// <c>w:tcPr/w:tcMar</c> — margins the style gives every cell, which stand above the table's own
/// <c>w:tblCellMar</c> and under a cell's own <c>w:tcMar</c> (<c>TableStyleParser.ResolveStyleCellMargin</c>).
/// </summary>
sealed record TableStyleBorderInfo(
    CellBorders Outer,
    BorderEdge InsideH,
    BorderEdge InsideV,
    string? BackgroundColorHex,
    int RowBandSize,
    int ColBandSize,
    double CellSpacingPoints,
    Dictionary<TableStyleOverrideValues, ConditionalFormat>? Conditionals,
    CellVerticalAlignment? VerticalAlignment = null,
    CellSpacing? DefaultCellPadding = null,
    DeclaredRunProperties? RunProperties = null,
    double? IndentPoints = null,
    bool CannotSplit = false,
    TableCellMargin? CellMargin = null)
{
    /// <summary>
    /// This style's text on the edges, shading and margins of <paramref name="other"/>.
    /// </summary>
    public TableStyleBorderInfo DrawnAs(TableStyleBorderInfo other)
    {
        Dictionary<TableStyleOverrideValues, ConditionalFormat>? conditionals = null;
        foreach (var region in (other.Conditionals?.Keys.ToList() ?? []).Union(Conditionals?.Keys.ToList() ?? []))
        {
            var drawn = other.Conditionals?.GetValueOrDefault(region);
            var text = Conditionals?.GetValueOrDefault(region);
            conditionals ??= [];
            conditionals[region] = new(drawn?.Borders, drawn?.BackgroundColorHex, text?.RunColorHex, text?.RunProperties, text?.Alignment);
        }

        return other with
        {
            Conditionals = conditionals,
            RunProperties = RunProperties
        };
    }
}
