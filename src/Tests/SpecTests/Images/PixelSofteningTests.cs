/// <summary>
/// The blur under soft edges and <c>a:blur</c> (<see cref="PixelSoftening"/>): what it makes of a line of pixels,
/// and that it takes no longer for a wide radius or a thin picture than their pixels are many.
/// </summary>
public class PixelSofteningTests
{
    [Test]
    // Down to a pixel across and up to a radius many times the picture, where nothing is left of it
    [Arguments(40, 25)]
    [Arguments(25, 40)]
    [Arguments(60, 3)]
    [Arguments(3, 60)]
    [Arguments(1, 50)]
    [Arguments(2, 2)]
    [Arguments(1, 1)]
    public async Task A_blur_is_three_boxes_one_after_another(int width, int height)
    {
        var random = new Random(width * 100 + height);
        foreach (var deviation in new[] {0.2, 0.7, 1.4, 2, 3.3, 5, 8, 9.5, 14, 25, 41, 90, 200})
        {
            var pixels = new byte[width * height * 4];
            random.NextBytes(pixels);

            // A row and a column with nothing in them
            pixels.AsSpan(height / 2 * width * 4, width * 4).Clear();
            for (var row = 0; row < height; row++)
            {
                pixels.AsSpan((row * width + width / 3) * 4, 4).Clear();
            }

            var expected = Boxes(pixels, width, height, Math.Min(deviation, 4 * Math.Max(width, height)));
            PixelSoftening.Blur(pixels, width, height, deviation);

            // It works in single precision and this in double, so a value half way between two may round either way
            await Assert.That(pixels.Zip(expected, (made, wanted) => Math.Abs(made - wanted)).Max()).IsLessThanOrEqualTo(1).Because($"a deviation of {deviation}");
        }
    }

    // A picture a point wide and 169,000 tall is four pixels by 700,000 at 300 dpi, and its radius is the file's to
    // say: with the longer side about each of its rows the blur took a million steps to a pixel. Shorter ones here,
    // so that one that does again fails and does not hang.
    [Test]
    [Arguments(4, 2_000)]
    [Arguments(2_000, 4)]
    [Arguments(1, 20_000)]
    [Arguments(3_000, 300)]
    public async Task It_costs_its_pixels_however_thin_the_picture(int width, int height)
    {
        var pixels = new byte[width * height * 4];
        pixels.AsSpan().Fill(255);
        foreach (var deviation in new[] {1, 40, 290, 5_000, 1e9})
        {
            // A look at each value both ways, and at most three passes over three times the line it is in
            var most = 2L * pixels.Length * (1 + 3 * 3);
            await Assert.That(PixelSoftening.Blur(pixels, width, height, deviation)).IsLessThanOrEqualTo(most).Because($"a blur of {deviation}");
            await Assert.That(PixelSoftening.SoftenEdges(pixels, width, height, deviation, deviation)).IsLessThanOrEqualTo(most).Because($"a soft edge of {deviation}");
            pixels.AsSpan().Fill(255);
        }

        // Of one value the lines without any are only looked at: it is in one row, and that is blurred over fewer
        // than 130 columns
        pixels.AsSpan().Clear();
        pixels[^1] = 255;
        await Assert.That(PixelSoftening.Blur(pixels, width, height, 40)).IsLessThanOrEqualTo(2L * pixels.Length + 9 * (width + height * Math.Min(width, 130)));
    }

    // The box blurs as they are defined, over a picture with room about it for all three
    static byte[] Boxes(byte[] pixels, int width, int height, double deviation)
    {
        var variance = deviation * deviation / 3;
        var radius = (int) Math.Floor((Math.Sqrt(12 * variance + 1) - 1) / 2);
        var outer = (2 * radius + 1) * (radius * (radius + 1.0) - 3 * variance) / (6 * (variance - (radius + 1.0) * (radius + 1.0)));
        var blurred = (byte[]) pixels.Clone();
        for (var channel = 0; channel < 4; channel++)
        {
            for (var row = 0; row < height; row++)
            {
                Line(row * width * 4 + channel, 4, width);
            }

            for (var column = 0; column < width; column++)
            {
                Line(column * 4 + channel, width * 4, height);
            }
        }

        return blurred;

        void Line(int start, int step, int length)
        {
            var past = 3 * (radius + 1);
            var line = new double[length + 2 * past];
            for (var index = 0; index < length; index++)
            {
                line[past + index] = blurred[start + index * step];
            }

            for (var pass = 0; pass < 3; pass++)
            {
                // The sum up to each place, so that a box is a difference
                var sums = new double[line.Length + 1];
                for (var index = 0; index < line.Length; index++)
                {
                    sums[index + 1] = sums[index] + line[index];
                }

                line =
                [
                    .. Enumerable.Range(0, line.Length)
                        .Select(_ => (Sum(sums, _ - radius, _ + radius) * (1 - outer) + Sum(sums, _ - radius - 1, _ + radius + 1) * outer) / (2 * radius + 1 + 2 * outer))
                ];
            }

            for (var index = 0; index < length; index++)
            {
                blurred[start + index * step] = (byte) Math.Clamp(line[past + index] + 0.5, 0, 255);
            }
        }

        static double Sum(double[] sums, int from, int to) =>
            sums[Math.Min(to + 1, sums.Length - 1)] - sums[Math.Max(from, 0)];
    }
}
