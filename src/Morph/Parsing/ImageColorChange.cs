/// <summary>
/// <c>a:clrChange</c>, Word's and PowerPoint's Set Transparent Color: the pixels of one colour become
/// another, which that command writes as the same colour at no opacity. The colours are <c>RRGGBB</c>, or
/// <c>AARRGGBB</c> where they are not opaque.
/// </summary>
/// <remarks>
/// Read off the pictures Word 16 stores in its XPS and off PowerPoint 16's slides (2026-12-24):
/// <list type="bullet">
/// <item>A pixel is replaced where each of its channels, alpha too, is within one level of the colour
/// asked for: 199 to 201 for 200, and not 198 or 202. The colours are compared multiplied by their alpha
/// as Office holds them, in whole levels for the pixel and unrounded for the colour, so for the usual
/// opaque colour a pixel has to be all but opaque (an alpha of 254 is, 253 is not).</item>
/// <item>It becomes the new colour whole, opacity too: opaque green is opaque green, whatever the
/// pixel's own alpha was.</item>
/// <item><c>useA="0"</c> leaves alpha out of it: the colour has to be the very one, whatever the alpha it
/// is read back from (<see cref="PixelAlpha.Held"/>), and the pixel takes the new colour and keeps its own
/// alpha. A colour cleared that way changes nothing.</item>
/// </list>
/// </remarks>
sealed record ImageColorChange(string FromHex, string ToHex, bool UsesAlpha = true) : ImageRecolorStep
{
    public override int Rank => 0;

    public override void Apply(Span<byte> pixels)
    {
        if (!FromHex.TryParseArgb(out var fromAlpha, out var fromRed, out var fromGreen, out var fromBlue) ||
            !ToHex.TryParseArgb(out var toAlpha, out var toRed, out var toGreen, out var toBlue))
        {
            return;
        }

        if (!UsesAlpha)
        {
            for (var index = 0; index + 3 < pixels.Length; index += 4)
            {
                var alpha = pixels[index + 3];
                if (PixelAlpha.Held(pixels[index], alpha) == fromRed &&
                    PixelAlpha.Held(pixels[index + 1], alpha) == fromGreen &&
                    PixelAlpha.Held(pixels[index + 2], alpha) == fromBlue)
                {
                    pixels[index] = toRed;
                    pixels[index + 1] = toGreen;
                    pixels[index + 2] = toBlue;
                }
            }

            return;
        }

        var (lowRed, highRed) = Range(fromRed);
        var (lowGreen, highGreen) = Range(fromGreen);
        var (lowBlue, highBlue) = Range(fromBlue);
        for (var index = 0; index + 3 < pixels.Length; index += 4)
        {
            var alpha = pixels[index + 3];
            if (Math.Abs(alpha - fromAlpha) <= 1 &&
                Within(pixels[index], alpha, lowRed, highRed) &&
                Within(pixels[index + 1], alpha, lowGreen, highGreen) &&
                Within(pixels[index + 2], alpha, lowBlue, highBlue))
            {
                pixels[index] = toRed;
                pixels[index + 1] = toGreen;
                pixels[index + 2] = toBlue;
                pixels[index + 3] = toAlpha;
            }
        }

        // The whole levels within one of a channel of the colour, multiplied by its alpha.
        (int Low, int High) Range(byte channel)
        {
            var value = channel * fromAlpha / 255d;
            return ((int) Math.Ceiling(value - 1), (int) Math.Floor(value + 1));
        }

        static bool Within(byte channel, byte alpha, int low, int high)
        {
            var value = PixelAlpha.Scaled(channel, alpha);
            return value >= low && value <= high;
        }
    }
}
