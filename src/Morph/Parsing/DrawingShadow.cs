/// <summary>
/// The shadow a shape, a picture or a text box casts (<c>a:outerShdw</c>), in points: all that it draws, its fill
/// and its line together, in one colour, as clear as each part of it is, grown, moved and blurred.
/// </summary>
/// <remarks>
/// Word-probed (Word 16, 2026-12-28, 28 shapes and pictures in a line of text, alone and in a group). The shadow of
/// a line round nothing is a line and nothing within it, and that of a line round a fill reaches as far out as the
/// line. A fill half clear casts one half as dark, a gradient that clears one that clears with it, and a picture
/// with a hole one with a hole. It is turned with what casts it, and it is thrown the same way on the page whatever
/// the turn unless <see cref="Turns"/>, when it is thrown that way from the shape as it stood unturned and
/// unmirrored. It grows about the point <c>algn</c> names.
/// </remarks>
/// <param name="AcrossPoints">How far to the right it is thrown.</param>
/// <param name="DownPoints">How far down it is thrown.</param>
/// <param name="ColorHex">Its colour, six hex digits.</param>
/// <param name="Alpha">How opaque it is under what is opaque, 0 to 1.</param>
/// <param name="BlurPoints">The radius it is blurred by, as <see cref="ImageSoftening.BlurPoints"/>.</param>
sealed record DrawingShadow(double AcrossPoints, double DownPoints, string ColorHex, double Alpha = 1, double BlurPoints = 0)
{
    /// <summary>How many times as wide as the drawing it is.</summary>
    public double ScaleX { get; init; } = 1;

    /// <summary>How many times as tall as the drawing it is.</summary>
    public double ScaleY { get; init; } = 1;

    /// <summary>The point that stays where it is as the shadow grows, as a part of the drawing's box.</summary>
    public (double X, double Y) Held { get; init; } = (0.5, 1);

    /// <summary>Whether it is thrown another way as the drawing turns and is mirrored (<c>rotWithShape</c>).</summary>
    public bool Turns { get; init; } = true;

    /// <summary>
    /// How far it is thrown from a drawing so turned and mirrored, across and down whatever the drawing stands on,
    /// which is itself turned by <paramref name="ground"/>.
    /// </summary>
    public (double X, double Y) Thrown(double rotationDegrees, bool flipHorizontal, bool flipVertical, double ground = 0) =>
        Turns
            ? Turned((flipHorizontal ? -AcrossPoints : AcrossPoints, flipVertical ? -DownPoints : DownPoints), rotationDegrees)
            : Turned((AcrossPoints, DownPoints), -ground);

    /// <summary>The same in the drawing's own axes, for what turns and mirrors the shadow with it.</summary>
    public (double X, double Y) Within(double rotationDegrees, bool flipHorizontal, bool flipVertical)
    {
        if (Turns)
        {
            return (AcrossPoints, DownPoints);
        }

        var (x, y) = Turned((AcrossPoints, DownPoints), -rotationDegrees);
        return (flipHorizontal ? -x : x, flipVertical ? -y : y);
    }

    /// <summary>
    /// Its box from the corner of the drawing's, both as they are before they are turned, each about its own middle.
    /// </summary>
    public (double X, double Y, double Width, double Height) Box(double width, double height, double rotationDegrees, bool flipHorizontal, bool flipVertical, double ground = 0)
    {
        // How far growing about the held point takes the middle
        var grown = (X: (0.5 - Held.X) * width * (ScaleX - 1), Y: (0.5 - Held.Y) * height * (ScaleY - 1));
        var (growX, growY) = Turned((flipHorizontal ? -grown.X : grown.X, flipVertical ? -grown.Y : grown.Y), rotationDegrees);
        var (thrownX, thrownY) = Thrown(rotationDegrees, flipHorizontal, flipVertical, ground);
        return (
            growX + thrownX + width * (1 - ScaleX) / 2,
            growY + thrownY + height * (1 - ScaleY) / 2,
            width * ScaleX,
            height * ScaleY);
    }

    static (double X, double Y) Turned((double X, double Y) point, double degrees)
    {
        if (degrees == 0)
        {
            return point;
        }

        var (sine, cosine) = Math.SinCos(degrees * Math.PI / 180);
        return (point.X * cosine - point.Y * sine, point.X * sine + point.Y * cosine);
    }
}
