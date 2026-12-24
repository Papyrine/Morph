/// <summary>
/// One piece of a <see cref="PlacedFanGradient"/>: a polygon, and the line its linear gradient runs along.
/// </summary>
sealed record GradientPiece(
    IReadOnlyList<(double X, double Y)> Outline,
    (double X, double Y) Start,
    (double X, double Y) End);
