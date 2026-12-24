/// <summary>
/// A recolour that is the same affine map of every pixel's channels, stated as its three output rows.
/// Backends differ on matrix layout — Skia's colour matrix is row-major over output channels,
/// ImageSharp's <c>ColorMatrix</c> is its transpose — so the recipe is stated as rows rather than as a
/// flat array that invites a silent transposition.
/// </summary>
sealed record ImageColorMatrix(ImageColorRow Red, ImageColorRow Green, ImageColorRow Blue) : ImageRecolorStep
{
    public override int Rank => 2;

    /// <summary><c>a:grayscl</c>: the plain ramp from black to white.</summary>
    public static ImageColorMatrix Grayscale { get; } = Duotone(null, null);

    /// <summary>
    /// <c>a:duotone</c> maps luminance onto a dark to light ramp: <c>dark + L * (light - dark)</c> in each
    /// channel, which is the luminance row scaled by the channel's span and offset by its dark end. Word's
    /// Recolor gallery pairs a dark colour with white and letters/02 pairs black with a tinted accent, so
    /// neither end can be assumed. An end that did not resolve is the ramp's natural one, black or white,
    /// so a half-resolved duotone is still a ramp and not one flat colour.
    /// </summary>
    public static ImageColorMatrix Duotone(string? darkHex, string? lightHex)
    {
        var (darkRed, darkGreen, darkBlue) = Channels(darkHex, 0);
        var (lightRed, lightGreen, lightBlue) = Channels(lightHex, 1);
        return new(
            Luminance(lightRed - darkRed, darkRed),
            Luminance(lightGreen - darkGreen, darkGreen),
            Luminance(lightBlue - darkBlue, darkBlue));
    }

    /// <summary>
    /// Word's washout, brightness +70% then contrast -50%: <c>((c * 1.7) - 0.5) * 0.5 + 0.5</c>, which is
    /// <c>c * 0.85 + 0.25</c>.
    /// </summary>
    public static ImageColorMatrix Washout { get; } = new(new(0.85f, 0, 0, 0.25f), new(0, 0.85f, 0, 0.25f), new(0, 0, 0.85f, 0.25f));

    public override void Apply(Span<byte> pixels)
    {
        for (var index = 0; index + 3 < pixels.Length; index += 4)
        {
            float red = pixels[index], green = pixels[index + 1], blue = pixels[index + 2];
            pixels[index] = Channel(Red, red, green, blue);
            pixels[index + 1] = Channel(Green, red, green, blue);
            pixels[index + 2] = Channel(Blue, red, green, blue);
        }
    }

    static byte Channel(ImageColorRow row, float red, float green, float blue) =>
        (byte) (Math.Clamp(row.Red * red + row.Green * green + row.Blue * blue + row.Offset * 255, 0, 255) + 0.5f);

    // Rec. 709 luminance, scaled and offset onto one output channel.
    static ImageColorRow Luminance(float scale, float offset) =>
        new(0.2126f * scale, 0.7152f * scale, 0.0722f * scale, offset);

    static (float Red, float Green, float Blue) Channels(string? hex, float fallback)
    {
        if (hex != null &&
            hex.TryParse(out var red, out var green, out var blue))
        {
            return (red / 255f, green / 255f, blue / 255f);
        }

        return (fallback, fallback, fallback);
    }
}
