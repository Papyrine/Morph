/// <summary>
/// What a picture's effect list does to how sharp it is drawn, in points: <see cref="EdgePoints"/> is the
/// radius of its soft edges (<c>a:softEdge@rad</c>) and <see cref="BlurPoints"/> that of a blur of the
/// whole of it (<c>a:blur@rad</c>), 0 for one it does not have. A blur spreads beyond the picture unless its
/// <c>grow</c> is off, which <see cref="BlurSpreads"/> says, and it is then cut at the picture's box.
/// <see cref="SoftPictures"/> draws it.
/// </summary>
sealed record ImageSoftening(double EdgePoints, double BlurPoints = 0, bool BlurSpreads = true)
{
    /// <summary>
    /// The colour, and how opaque, where what is drawn is the shadow of the drawing (<see cref="DrawingShadow"/>):
    /// that colour all over, as clear as the drawing is. Null for the drawing itself.
    /// </summary>
    public (string ColorHex, double Alpha)? Shadow { get; init; }

    /// <summary>The same of a drawing this many times the size.</summary>
    public ImageSoftening Scaled(double scale) =>
        this with
        {
            EdgePoints = EdgePoints * scale,
            BlurPoints = BlurPoints * scale
        };

    /// <summary>
    /// The deviation of the bell curve Office softens with: a third of the radius, for an edge and for a
    /// blur (Word 16 and PowerPoint 16, radii of 1 to 75pt, 2026-12-24).
    /// </summary>
    public static double Deviation(double radius) => radius / 3;

    /// <summary>
    /// How far a soft edge cuts the picture back before it is blurred: it is half clear nine tenths of the
    /// radius inside its own edge, so it stays within its box (the same measurements).
    /// </summary>
    public static double Inset(double radius) => radius * 0.9;
}
