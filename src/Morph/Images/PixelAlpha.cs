/// <summary>
/// The alpha of decoded pixels, four bytes to each: red, green, blue, alpha. A picture is read with its
/// colours apart from its alpha, which is how a file holds them and a recolour takes them, and is scaled
/// and blurred with them multiplied by it, so that what is clear lends no colour to its neighbours.
/// </summary>
static class PixelAlpha
{
    /// <summary>Multiplies each pixel's colours by its alpha.</summary>
    public static void Multiply(Span<byte> pixels)
    {
        for (var index = 0; index + 3 < pixels.Length; index += 4)
        {
            var alpha = pixels[index + 3];
            if (alpha == 255)
            {
                continue;
            }

            pixels[index] = Scaled(pixels[index], alpha);
            pixels[index + 1] = Scaled(pixels[index + 1], alpha);
            pixels[index + 2] = Scaled(pixels[index + 2], alpha);
        }
    }

    /// <summary>Takes each pixel's alpha out of its colours again, which is how a PNG holds them.</summary>
    public static void Divide(Span<byte> pixels)
    {
        for (var index = 0; index + 3 < pixels.Length; index += 4)
        {
            var alpha = pixels[index + 3];
            if (alpha is 0 or 255)
            {
                continue;
            }

            pixels[index] = Divided(pixels[index], alpha);
            pixels[index + 1] = Divided(pixels[index + 1], alpha);
            pixels[index + 2] = Divided(pixels[index + 2], alpha);
        }

        static byte Divided(byte value, byte alpha) =>
            (byte) Math.Min(255, (value * 255 + alpha / 2) / alpha);
    }

    /// <summary>
    /// A channel of a pixel as Office reads it back: it holds the colours multiplied by the alpha, in whole
    /// levels, so one that is not opaque has lost some of what its file said. 200 at an alpha of 128 is
    /// 199, and at 1 it is 255 (the pictures of Word 16's XPS, at every alpha, 2026-12-24).
    /// </summary>
    public static byte Held(byte value, byte alpha) =>
        alpha switch
        {
            255 => value,
            0 => 0,
            _ => (byte) Math.Min(255, Scaled(value, alpha) * 255 / alpha)
        };

    /// <summary>Fades each pixel to an opacity of 0 to 1; one of more leaves it as it is.</summary>
    public static void Fade(Span<byte> pixels, double opacity)
    {
        if (opacity >= 1)
        {
            return;
        }

        var level = (byte) Math.Round(Math.Clamp(opacity, 0, 1) * 255);
        for (var index = 3; index < pixels.Length; index += 4)
        {
            pixels[index] = Scaled(pixels[index], level);
        }
    }

    /// <summary>
    /// Paints each pixel in one colour, six hex digits, as opaque as it was times <paramref name="opacity"/>, its
    /// colours multiplied by its alpha.
    /// </summary>
    public static void Paint(Span<byte> pixels, string colorHex, double opacity)
    {
        var color = Convert.FromHexString(colorHex);
        var level = (byte) Math.Round(Math.Clamp(opacity, 0, 1) * 255);
        for (var index = 0; index + 3 < pixels.Length; index += 4)
        {
            var alpha = Scaled(pixels[index + 3], level);
            pixels[index] = Scaled(color[0], alpha);
            pixels[index + 1] = Scaled(color[1], alpha);
            pixels[index + 2] = Scaled(color[2], alpha);
            pixels[index + 3] = alpha;
        }
    }

    /// <summary>A channel multiplied by an alpha, rounded to a whole level.</summary>
    public static byte Scaled(byte value, byte alpha) =>
        (byte) ((value * alpha + 127) / 255);
}
