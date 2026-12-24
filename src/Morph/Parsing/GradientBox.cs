/// <summary>
/// A rectangle given as how far in from each side of a box it stands, in fractions of the box
/// (<c>a:fillToRect</c>, <c>a:tileRect</c>). Below zero is outside the box.
/// </summary>
readonly record struct GradientBox(double Left, double Top, double Right, double Bottom)
{
    /// <summary>The middle of the box, where a path runs from that names no <c>a:fillToRect</c>.</summary>
    public static GradientBox Centre { get; } = new(0.5, 0.5, 0.5, 0.5);

    /// <summary>The same rectangle in a box mirrored left to right.</summary>
    public GradientBox Mirrored() =>
        new(Right, Top, Left, Bottom);
}
