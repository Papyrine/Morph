using System.Numerics;

/// <summary>
/// A shape's gradient where it stands (<see cref="GradientPlacement"/>), in one of the forms a painter
/// draws: <see cref="PlacedLinearGradient"/>, <see cref="PlacedRadialGradient"/> or
/// <see cref="PlacedFanGradient"/>.
/// </summary>
/// <param name="Stops">The stops to draw, positions 0..1; the colours at the ends run on past them.</param>
abstract record PlacedGradient(IReadOnlyList<GradientStop> Stops)
{
    /// <summary>The gradient moved, turned or mirrored.</summary>
    public abstract PlacedGradient Transformed(Matrix3x2 transform);

    protected static (double X, double Y) Map((double X, double Y) point, Matrix3x2 transform) =>
        (point.X * transform.M11 + point.Y * transform.M21 + transform.M31,
         point.X * transform.M12 + point.Y * transform.M22 + transform.M32);
}
