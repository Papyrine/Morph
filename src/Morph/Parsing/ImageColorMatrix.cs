/// <summary>
/// A recolour that is the same affine map of every pixel's channels, stated as its three output rows.
/// Backends differ on matrix layout — Skia's colour matrix is row-major over output channels,
/// ImageSharp's <c>ColorMatrix</c> is its transpose — so the recipe is stated as rows rather than as a
/// flat array that invites a silent transposition.
/// </summary>
sealed record ImageColorMatrix(ImageColorRow Red, ImageColorRow Green, ImageColorRow Blue) : ImageRecolorStep
{
    // What stands in for the endless slope of a contrast of 100%, which leaves a channel off below the
    // middle and full from it up.
    const double steepest = 1000;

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
            Ramp(lightRed - darkRed, darkRed),
            Ramp(lightGreen - darkGreen, darkGreen),
            Ramp(lightBlue - darkBlue, darkBlue));
    }

    /// <summary>
    /// <c>a:lum</c>, a brightness and a contrast of -1 to 1, on each channel by itself:
    /// <c>slope * (c - 0.5) + 0.5 + brightness * (1 + slope) / 2</c>, where the slope is <c>1 + contrast</c>
    /// for a contrast below 0 and <c>1 / (1 - contrast)</c> for one above. Word's Washout, brightness 70%
    /// and contrast -70%, is <c>0.3 * c + 0.805</c>. Measured on the grey ramps Word 16 writes to an XPS for
    /// 18 pairs of the two, to a level everywhere (2026-12-24). Null for a pair that changes nothing.
    /// </summary>
    public static ImageColorMatrix? Brightness(double brightness, double contrast)
    {
        brightness = Math.Clamp(brightness, -1, 1);
        contrast = Math.Clamp(contrast, -1, 1);
        if (brightness == 0 &&
            contrast == 0)
        {
            return null;
        }

        var slope = contrast < 0 ? 1 + contrast : 1 / Math.Max(1 - contrast, 1 / steepest);
        var offset = 0.5 - slope / 2 + brightness * (1 + slope) / 2;
        return new(
            new((float) slope, 0, 0, (float) offset),
            new(0, (float) slope, 0, (float) offset),
            new(0, 0, (float) slope, (float) offset));
    }

    /// <summary>
    /// Each channel this far towards white, or below zero towards black: how Office fills a path of a shape that is
    /// lighter or darker than the rest, with a picture as with a colour (<see cref="ShapeLayer.Shade"/>). Word 16
    /// shows a C00000 a picture has as D96666 where the path is <c>lighten</c> (2026-12-28).
    /// </summary>
    public static ImageColorMatrix Shade(double shade)
    {
        var slope = (float) (1 - Math.Abs(shade));
        var offset = (float) Math.Max(shade, 0);
        return new(
            new(slope, 0, 0, offset),
            new(0, slope, 0, offset),
            new(0, 0, slope, offset));
    }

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
    static ImageColorRow Ramp(float scale, float offset) =>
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
