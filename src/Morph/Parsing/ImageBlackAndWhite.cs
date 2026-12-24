/// <summary>
/// <c>a:biLevel</c>, the Black and White of Office's Recolor gallery: each pixel white where its luminance
/// reaches the threshold and black where it does not, its alpha kept.
/// </summary>
/// <remarks>
/// Word 16 and PowerPoint 16 draw 32,768 random colours alike at each of the thresholds 25, 33, 50, 62.5
/// and 75% (2026-12-24). The luminance is Rec. 709's at four places (0.2125, 0.7154, 0.0721) of the sRGB
/// levels as they are, whatever the pixel's alpha but for what that has cost them
/// (<see cref="PixelAlpha.Held"/>), and white is what reaches the threshold rounded to a whole level: 128
/// at 50%, 191 at 75%. That puts all but 3 of the 163,840 on the side Office does, where Rec. 601's weights
/// miss one in twenty.
/// </remarks>
sealed record ImageBlackAndWhite(double Threshold) : ImageRecolorStep
{
    public override int Rank => 1;

    public override void Apply(Span<byte> pixels)
    {
        var reached = (int) Math.Round(Math.Clamp(Threshold, 0, 1) * 255, MidpointRounding.AwayFromZero) * 10000;
        for (var index = 0; index + 3 < pixels.Length; index += 4)
        {
            var alpha = pixels[index + 3];
            var luminance =
                PixelAlpha.Held(pixels[index], alpha) * 2125 +
                PixelAlpha.Held(pixels[index + 1], alpha) * 7154 +
                PixelAlpha.Held(pixels[index + 2], alpha) * 721;
            var level = luminance >= reached ? (byte) 255 : (byte) 0;
            pixels[index] = level;
            pixels[index + 1] = level;
            pixels[index + 2] = level;
        }
    }
}
