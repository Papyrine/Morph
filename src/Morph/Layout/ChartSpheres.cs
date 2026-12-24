using System.Numerics;

/// <summary>
/// The spheres a chart's 3-D bubbles (<c>c:bubble3D</c>) are drawn as, each a picture cut to its circle. No gradient
/// has the shades of a ball under three lights, and PowerPoint writes pictures of them into its PDFs too.
///
/// Read off the pixels of PowerPoint 16's drawings of spheres 427 pixels across (2026-12-25): seven colours are each
/// within a level of 255 at the mean and 14 at the most, near the rim, and three sizes are shaded alike. A light gives
/// a colour its share of it the straighter it falls and white where it is mirrored to the viewer, as on the faces of
/// other 3-D charts (<see cref="ChartLight"/>), whose white is as tight. Nothing is lit everywhere.
/// </summary>
sealed class ChartSpheres
{
    // The way to each light, up and towards the viewer, and how much of a colour it gives: one from over the left
    // shoulder, one from below, and one from behind that lights the rim
    static readonly (Vector3 From, double Strength)[] lights =
    [
        (new(-0.2709f, 0.6512f, 0.7089f), 1.135),
        (new(0.2445f, -0.8528f, 0.4614f), 0.505),
        (new(-0.2845f, -0.562f, -0.7767f), 0.980)
    ];

    // The white each mirrors, and the power of how straight it does
    const double mirrored = 74.2;
    const int tightness = 8;

    // How many pixels across a picture is. The largest, stretched to 427, is 0.6 of a level off at the mean.
    const int smallestSide = 32;
    const int largestSide = 128;

    // The most pixels one chart's spheres are drawn in, however many colours the file gives them: 128 of the largest.
    // Any more are flat.
    const int mostPixels = 128 * largestSide * largestSide;

    readonly Dictionary<(string Color, double Alpha, int Side), byte[]> pictures = [];
    int left = mostPixels;

    /// <summary>
    /// The paint of a sphere so far across, in points. Those of one colour share a picture for each doubling of their
    /// size.
    /// </summary>
    public ChartPaint Paint(string color, double alpha, float diameter)
    {
        var side = smallestSide;
        while (side < diameter &&
               side < largestSide)
        {
            side *= 2;
        }

        if (!pictures.TryGetValue((color, alpha, side), out var picture))
        {
            if (side * side > left)
            {
                return new(color)
                {
                    Alpha = alpha
                };
            }

            left -= side * side;
            pictures[(color, alpha, side)] = picture = Picture(color, alpha, side);
        }

        return new(color)
        {
            Alpha = alpha,
            Picture = new(picture, "image/png")
            {
                Opacity = alpha
            }
        };
    }

    // The sphere that fills a square, what is outside it in the shade of the rim nearest, for a smoothed edge to take
    static byte[] Picture(string color, double alpha, int side)
    {
        var value = Convert.ToInt32(color, 16);
        var pixels = new byte[side * side * 4];
        for (var row = 0; row < side; row++)
        {
            for (var column = 0; column < side; column++)
            {
                var (across, up) = ((column + 0.5f) * 2 / side - 1, 1 - (row + 0.5f) * 2 / side);
                var (share, white) = Lit(across, up);

                // The white is as strong on a sphere that is seen through
                white /= Math.Max(alpha, 0.01);
                var at = (row * side + column) * 4;
                for (var channel = 0; channel < 3; channel++)
                {
                    pixels[at + channel] = (byte) Math.Clamp(Math.Round((value >> 16 - 8 * channel & 0xFF) * share + white), 0, 255);
                }

                pixels[at + 3] = 255;
            }
        }

        using var stream = new MemoryStream();
        PngWriter.Write(stream, pixels, side, side, side * 4);
        return stream.ToArray();
    }

    // How much of its colour a sphere shows at a place, and the white over it: from -1 at its left and foot to 1
    static (double Share, double White) Lit(float across, float up)
    {
        var square = across * across + up * up;
        if (square > 1)
        {
            var reach = MathF.Sqrt(square);
            (across, up, square) = (across / reach, up / reach, 1);
        }

        var front = new Vector3(across, up, MathF.Sqrt(1 - square));
        double share = 0;
        double white = 0;
        foreach (var (from, strength) in lights)
        {
            var falls = Vector3.Dot(front, from);
            if (falls <= 0)
            {
                continue;
            }

            share += strength * falls;
            white += strength * mirrored * Math.Pow(Math.Max(0, 2 * falls * front.Z - from.Z), tightness);
        }

        return (share, white);
    }
}
