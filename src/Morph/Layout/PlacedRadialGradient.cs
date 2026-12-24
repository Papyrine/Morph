using System.Numerics;

/// <summary>
/// A gradient from a focus out to a circle: the first stop at <paramref name="Focus"/>, which is inside the
/// circle, and the last where a ray from there meets it.
/// </summary>
/// <param name="Shape">
/// What takes the circle to where it is drawn: the identity, or what makes it an ellipse.
/// </param>
sealed record PlacedRadialGradient(
    (double X, double Y) Centre,
    double Radius,
    (double X, double Y) Focus,
    Matrix3x2 Shape,
    IReadOnlyList<GradientStop> Stops) :
    PlacedGradient(Stops)
{
    public override PlacedGradient Transformed(Matrix3x2 transform)
    {
        if (transform.IsIdentity)
        {
            return this;
        }

        if (Shape.IsIdentity)
        {
            // Only ever turned or mirrored, so the circle stays one of the same size
            return this with
            {
                Centre = Map(Centre, transform),
                Focus = Map(Focus, transform)
            };
        }

        return this with
        {
            Shape = Shape * transform
        };
    }
}
