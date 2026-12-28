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
/// <param name="EvenOdd">Whether the fill leaves out what the contours cover an even number of times.</param>
/// <param name="LineCentred">
/// Whether the line of a picture cut to the shape is centred on the contours, as a shape's own is, rather than outside
/// them (<see cref="CutPictureLine"/>).
/// </param>
sealed record ShapeLayer(
    IReadOnlyList<IReadOnlyList<(double X, double Y)>> Subpaths,
    bool Filled,
    bool Stroked,
    bool Open = false,
    double Shade = 0,
    bool HasOwnEdges = false,
    bool EvenOdd = false,
    bool LineCentred = false)
{
    /// <summary>
    /// The <see cref="Shade"/> of a path that is <c>lighten</c>, and below zero one that is <c>darken</c>.
    /// PowerPoint fills a 4472C4 can (2026-12-24) with 8FAADC and 294476 where it is lighter and darker, two
    /// fifths of the way, and with 698ED0 and 375C9E where it is less so (<see cref="Less"/>): 50 parts in 255.
    /// A freeform's own paths come to the same.
    /// </summary>
    public const double More = 0.4;

    /// <summary>The <see cref="Shade"/> of a path that is <c>lightenLess</c>, or below zero <c>darkenLess</c>.</summary>
    public const double Less = 50 / 255.0;
}
