/// <summary>
/// Office's blend of a gradient's colours, laid out as stops the painters draw linearly.
/// </summary>
/// <remarks>
/// <para>
/// A gradient from one opaque colour to another, or out to the other and back to the first, has its colours
/// mixed as light, in gamma 2.2, and the share of the second eased: it is the area under a bell curve cut
/// off at two standard deviations either side (GDI+'s sigma blend). Out and back along a path is mixed so
/// but not eased. Every other gradient is a plain sRGB blend from stop to stop, the opacity included: one of
/// three colours, one with a stop short of an end or an end said twice, and one that is translucent
/// anywhere. Red to blue is (186, 0, 186) halfway in the first kinds and (128, 0, 128) in the last.
/// </para>
/// <para>
/// Probed 2026-12-24 with 58 gradients in a document, a slide and a sheet, along a line and along a path.
/// PowerPoint 16's export of a line from one colour to another is within half a level of the curve, Word's
/// page on the screen and Excel's pictures within the level or two their size leaves. The colour between may
/// stand anywhere (1, 10, 20, 30, 40, 50, 60, 80, 90 and 99% were asked), and each side of it is a curve of
/// its own; a last colour one level from the first is a third colour. Opaque is an opacity that comes to 255
/// of 255: 99.85% is and 99.8% is not.
/// </para>
/// <para>
/// What Word prints, and so its XPS and the references made of it, differs: along a line the colour between
/// is at 50% wherever the document puts it. The screen's is followed, which the other two agree with.
/// </para>
/// </remarks>
static class GradientBlend
{
    const double gamma = 2.2;

    /// <summary>How far, in levels of 255, a straight run between two of the stops laid may be from the curve.</summary>
    const double tolerance = 1;

    /// <summary>
    /// The shortest run between two of the stops laid. A channel that starts from 0 leaves it too steeply for
    /// any number of them.
    /// </summary>
    const double shortest = 1 / 128.0;

    /// <summary>How much of the bell curve lies within the two standard deviations: erf(√2).</summary>
    static readonly double withinTwoDeviations = Erf(Math.Sqrt(2));

    /// <summary>The gradient as Office draws it, in enough stops to draw linearly.</summary>
    public static GradientFill AsDrawn(GradientFill gradient)
    {
        var stops = gradient.AllStops;
        if (!IsMixedAsLight(stops))
        {
            return gradient;
        }

        var eased = stops.Count == 2 || gradient.Path == null;
        var drawn = new List<GradientStop>
        {
            stops[0]
        };
        for (var index = 0; index + 1 < stops.Count; index++)
        {
            var from = stops[index];
            var to = stops[index + 1];
            var first = Light(from.ColorHex);
            var second = Light(to.ColorHex);
            Lay(0, At(0), 1, At(1));
            drawn.Add(to);

            double[] At(double along) =>
                Mix(first, second, eased ? Bell(along) : along);

            void Lay(double start, double[] startColor, double end, double[] endColor)
            {
                if (end - start <= shortest ||
                    IsStraight(start, startColor, end, endColor))
                {
                    return;
                }

                var middle = (start + end) / 2;
                var color = At(middle);
                Lay(start, startColor, middle, color);
                drawn.Add(new(from.Position + (to.Position - from.Position) * middle, Hex(color), 1));
                Lay(middle, color, end, endColor);
            }

            bool IsStraight(double start, double[] startColor, double end, double[] endColor)
            {
                for (var quarter = 1; quarter < 4; quarter++)
                {
                    var share = quarter / 4.0;
                    var color = At(start + (end - start) * share);
                    for (var channel = 0; channel < 3; channel++)
                    {
                        var straight = startColor[channel] + (endColor[channel] - startColor[channel]) * share;
                        if (Math.Abs(color[channel] - straight) > tolerance)
                        {
                            return false;
                        }
                    }
                }

                return true;
            }
        }

        return gradient with
        {
            Stops = drawn
        };
    }

    /// <summary>The colour halfway between two colours, as Office blends them.</summary>
    public static string Midpoint(string firstHex, string secondHex) =>
        Hex(Mix(Light(firstHex), Light(secondHex), 0.5));

    /// <summary>The one colour that stands for a gradient where only one can be drawn: its average.</summary>
    public static string? Average(GradientFill? gradient)
    {
        if (gradient == null)
        {
            return null;
        }

        var stops = gradient.AllStops;
        return Hex(
            Enumerable.Range(0, 3).Select(channel =>
            {
                // The first and last colours run on to the ends of the box
                var total = Channel(stops[0].ColorHex, channel) * stops[0].Position +
                            Channel(stops[^1].ColorHex, channel) * (1 - stops[^1].Position);
                for (var index = 0; index + 1 < stops.Count; index++)
                {
                    total += (Channel(stops[index].ColorHex, channel) + Channel(stops[index + 1].ColorHex, channel)) / 2.0 *
                             (stops[index + 1].Position - stops[index].Position);
                }

                return total;
            }));
    }

    static bool IsMixedAsLight(IReadOnlyList<GradientStop> stops)
    {
        if (stops[0].Position != 0 ||
            stops[^1].Position != 1 ||
            stops.Any(_ => Math.Round(_.Alpha * 255) < 255))
        {
            return false;
        }

        return stops.Count == 2 ||
               stops.Count == 3 &&
               stops[1].Position is > 0 and < 1 &&
               stops[0].ColorHex.Equals(stops[2].ColorHex, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The colour with this share of the second's light, its channels 0..255 and not rounded.</summary>
    static double[] Mix(double[] first, double[] second, double share)
    {
        var color = new double[3];
        for (var channel = 0; channel < 3; channel++)
        {
            color[channel] = 255 * Math.Pow((1 - share) * first[channel] + share * second[channel], 1 / gamma);
        }

        return color;
    }

    /// <summary>The colour's channels as light, 0..1.</summary>
    static double[] Light(string hex)
    {
        var light = new double[3];
        for (var channel = 0; channel < 3; channel++)
        {
            light[channel] = Math.Pow(Channel(hex, channel) / 255.0, gamma);
        }

        return light;
    }

    /// <summary>The area under the bell curve from two deviations below its middle to this far along to two above.</summary>
    static double Bell(double along) =>
        Math.Clamp((1 + Erf((4 * along - 2) / Math.Sqrt(2)) / withinTwoDeviations) / 2, 0, 1);

    // The error function's Taylor series, which is asked for nothing past √2 here
    static double Erf(double value)
    {
        var term = value;
        var sum = value;
        for (var index = 1; index < 30; index++)
        {
            term *= -value * value / index;
            sum += term / (2 * index + 1);
        }

        return 2 / Math.Sqrt(Math.PI) * sum;
    }

    static string Hex(IEnumerable<double> color) =>
        string.Concat(color.Select(_ => ((int) Math.Round(Math.Clamp(_, 0, 255))).ToString("X2", CultureInfo.InvariantCulture)));

    static int Channel(string hex, int channel)
    {
        if (hex.Length >= 6 &&
            int.TryParse(hex.AsSpan(channel * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value))
        {
            return value;
        }

        return 0;
    }
}
