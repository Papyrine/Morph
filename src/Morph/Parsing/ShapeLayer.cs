/// <summary>
/// One of the parts a shape is painted in when a single outline cannot say it: a can's side, its lighter lid
/// and the line around both, or the open strokes of a pair of brackets round a fill that has none.
/// </summary>
/// <param name="Subpaths">The contours, in the unit square of the shape's box.</param>
/// <param name="Filled">Whether the shape's fill paints them.</param>
/// <param name="Stroked">Whether the shape's line runs along them.</param>
/// <param name="Open">Whether that line leaves the end of each apart from its beginning.</param>
/// <param name="Shade">How far the fill is taken towards white (1), or below zero towards black (-1).</param>
/// <param name="HasOwnEdges">Whether a gradient that runs out to the shape's edges runs to this part's own.</param>
sealed record ShapeLayer(
    IReadOnlyList<IReadOnlyList<(double X, double Y)>> Subpaths,
    bool Filled,
    bool Stroked,
    bool Open = false,
    double Shade = 0,
    bool HasOwnEdges = false);
