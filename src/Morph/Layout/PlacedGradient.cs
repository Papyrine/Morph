using System.Numerics;

/// <summary>
/// A shape's gradient where it stands (<see cref="GradientPlacement"/>), in one of the forms a painter
/// draws: <see cref="PlacedLinearGradient"/>, <see cref="PlacedRadialGradient"/> or
/// <see cref="PlacedFanGradient"/>.
/// </summary>
/// <param name="Stops">The stops to draw, positions 0..1; the colours at the ends run on past them.</param>
abstract record PlacedGradient(IReadOnlyList<GradientStop> Stops)
{
    /// <summary>The gradient moved, turned, mirrored or stretched.</summary>
    public abstract PlacedGradient Transformed(Matrix3x2 transform);

    /// <summary>
    /// The line a linear gradient runs along, taken with it. Its colours stand square to the line, and a
    /// stretch leaves them square to another: the line is worked out again from where the colours went.
    /// </summary>
    protected static ((double X, double Y) Start, (double X, double Y) End) MapAxis((double X, double Y) start, (double X, double Y) end, Matrix3x2 transform)
    {
        var from = Map(start, transform);
        var (across, down) = (end.X - start.X, end.Y - start.Y);
        var squared = across * across + down * down;
        if (IsRigid(transform) ||
            squared == 0 ||
            !Matrix3x2.Invert(transform, out var back))
        {
            return (from, Map(end, transform));
        }

        // How fast the colours change along each axis, before and after
        var (rateX, rateY) = (across / squared, down / squared);
        var x = back.M11 * rateX + back.M12 * rateY;
        var y = back.M21 * rateX + back.M22 * rateY;
        var rate = x * x + y * y;
        return (from, (from.X + x / rate, from.Y + y / rate));
    }

    /// <summary>Whether everything stays the size and the shape it was.</summary>
    protected static bool IsRigid(Matrix3x2 transform)
    {
        const double tolerance = 1e-5;
        return Math.Abs(transform.M11 * transform.M11 + transform.M12 * transform.M12 - 1) < tolerance &&
               Math.Abs(transform.M21 * transform.M21 + transform.M22 * transform.M22 - 1) < tolerance &&
               Math.Abs(transform.M11 * transform.M21 + transform.M12 * transform.M22) < tolerance;
    }

    protected static (double X, double Y) Map((double X, double Y) point, Matrix3x2 transform) =>
        (point.X * transform.M11 + point.Y * transform.M21 + transform.M31,
         point.X * transform.M12 + point.Y * transform.M22 + transform.M32);
}
