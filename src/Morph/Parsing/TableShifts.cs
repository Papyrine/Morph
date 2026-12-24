/// <summary>
/// How far Word stands a table from where its indent, alignment or offset alone would put its first
/// grid line, in points. In compatibility mode 15 what it places is the OUTER edge of the table's side rule,
/// so half the rule stands between the margin and the grid line. In modes 12 and 14 it is the text of the
/// first cell, where <see cref="TableProperties.IndentPoints"/> already allows for the cell's margin.
/// Resolved by <c>TableStyleParser.ResolveTableShifts</c>, which has the probe; all zero for a table of
/// any other source.
/// </summary>
readonly record struct TableShifts
{
    /// <summary>What a table at its indent adds to <see cref="TableProperties.IndentPoints"/>.</summary>
    public double Indented { get; init; }

    /// <summary>What a right-aligned table adds to standing with its last grid line at the right edge.</summary>
    public double RightAligned { get; init; }

    /// <summary>What a floating table adds to its offset (<see cref="TableProperties.FloatingXOffsetPoints"/>).</summary>
    public double Floating { get; init; }

    /// <summary>Where a table in a cell stands from the start of the cell's text.</summary>
    public double InCell { get; init; }

    /// <summary>
    /// From the first grid line back to the outer edge of the rule on it, where a centred or right-aligned
    /// table is put on a whole pixel by that edge (mode 15). Null where it goes by the measure's own left
    /// edge, as a table at its indent does in every mode.
    /// </summary>
    public double? OuterEdge { get; init; }
}
