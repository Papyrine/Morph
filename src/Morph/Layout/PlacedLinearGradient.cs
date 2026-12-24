using System.Numerics;

/// <summary>A gradient along a line, the first stop at <paramref name="Start"/> and the last at <paramref name="End"/>.</summary>
sealed record PlacedLinearGradient(
    (double X, double Y) Start,
    (double X, double Y) End,
    IReadOnlyList<GradientStop> Stops) :
    PlacedGradient(Stops)
{
    public override PlacedGradient Transformed(Matrix3x2 transform) =>
        transform.IsIdentity
            ? this
            : new PlacedLinearGradient(Map(Start, transform), Map(End, transform), Stops);
}
