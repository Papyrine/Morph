/// <summary>
/// Soft edges and blur on a drawn picture's pixels, four bytes to each with the colours multiplied by the
/// alpha, in time that depends on the pixels and not on the radius. Everything outside them is clear. Each
/// says how many values it went over, which is held to a few for each pixel however thin the picture is.
/// </summary>
static class PixelSoftening
{
    // A picture counts as there from this alpha up: along a ramp of alpha, 0 to 255 over 320 pixels, Word and
    // PowerPoint soften from the third pixel in. A half clear picture softens from its edge as an opaque one
    // does, and a step from 255 to 96 inside one is not softened.
    const byte solid = 2;

    // The bell curve is made of this many box blurs one after another.
    const int passes = 3;

    /// <summary>
    /// Fades the picture out towards its edge and towards the holes in it: what is left when a disc of
    /// <paramref name="inset"/> pixels goes round the inside of its outline, blurred by
    /// <paramref name="deviation"/>, is how much of each pixel's own alpha stays. The colours are not blurred.
    /// </summary>
    public static long SoftenEdges(Span<byte> pixels, int width, int height, double inset, double deviation)
    {
        var share = Inside(pixels, width, height, inset);
        var steps = Blur(share, width, height, 1, deviation);
        for (var index = 0; index < share.Length; index++)
        {
            var pixel = pixels.Slice(index * 4, 4);
            for (var channel = 0; channel < 4; channel++)
            {
                pixel[channel] = PixelAlpha.Scaled(pixel[channel], share[index]);
            }
        }

        return steps;
    }

    /// <summary>Blurs the picture by a bell curve of <paramref name="deviation"/> pixels.</summary>
    public static long Blur(Span<byte> pixels, int width, int height, double deviation) =>
        Blur(pixels, width, height, 4, deviation);

    // 255 for a pixel further than the inset from the nearest that is clear, 0 for one nearer, and the
    // share of the pixel that is further for the ring between: the distance to the nearest clear pixel down
    // each column, then along each row the least of the squares of those and of the columns between
    // (Meijster, Roerdink and Hesselink's transform, which takes each pixel four times whatever the disc).
    static byte[] Inside(ReadOnlySpan<byte> pixels, int width, int height, double inset)
    {
        const int far = 1 << 14;
        var down = new ushort[width * height];
        for (var column = 0; column < width; column++)
        {
            var distance = 0;
            for (var row = 0; row < height; row++)
            {
                var index = row * width + column;
                distance = pixels[index * 4 + 3] < solid ? 0 : Math.Min(distance + 1, far);
                down[index] = (ushort) distance;
            }

            distance = 0;
            for (var row = height - 1; row >= 0; row--)
            {
                var index = row * width + column;
                distance = Math.Min(distance + 1, down[index]);
                down[index] = (ushort) distance;
            }
        }

        var share = new byte[width * height];

        // The columns that are nearest along some stretch of the row, and where each one's stretch starts.
        // A clear column stands at each end of the row.
        var columns = new int[width + 2];
        var starts = new int[width + 2];
        for (var row = 0; row < height; row++)
        {
            var distances = down.AsSpan(row * width, width);
            var last = 0;
            columns[0] = -1;
            starts[0] = -1;
            for (var column = 0; column <= width; column++)
            {
                var distance = At(distances, column);
                while (last >= 0 &&
                       Square(starts[last] - columns[last]) + Square(At(distances, columns[last])) > Square(starts[last] - column) + Square(distance))
                {
                    last--;
                }

                if (last < 0)
                {
                    last = 0;
                    columns[0] = column;
                    starts[0] = -1;
                    continue;
                }

                var previous = columns[last];
                var start = 1 + FloorDivide(Square(column) - Square(previous) + Square(distance) - Square(At(distances, previous)), 2L * (column - previous));
                if (start <= width)
                {
                    last++;
                    columns[last] = column;
                    starts[last] = (int) start;
                }
            }

            for (var column = width; column >= 0; column--)
            {
                if (column < width)
                {
                    var nearest = Math.Sqrt(Square(column - columns[last]) + Square(At(distances, columns[last])));
                    share[row * width + column] = (byte) (Math.Clamp(nearest - inset, 0, 1) * 255 + 0.5);
                }

                if (column == starts[last])
                {
                    last--;
                }
            }
        }

        return share;

        static int At(ReadOnlySpan<ushort> distances, int column) =>
            column >= 0 && column < distances.Length ? distances[column] : 0;

        static long Square(long value) => value * value;

        static long FloorDivide(long value, long divisor) =>
            value >= 0 ? value / divisor : -((-value + divisor - 1) / divisor);
    }

    static long Blur(Span<byte> pixels, int width, int height, int channels, double deviation)
    {
        // Past the picture's own size nothing is left to tell two deviations apart by.
        deviation = Math.Min(deviation, 4.0 * Math.Max(width, height));
        if (deviation < 0.1)
        {
            return 0;
        }

        // A box blur whose outermost pixels count for a part, so that its deviation is the one asked for
        // exactly (Gwosdek, Grewenig, Bruhn and Weickert's extended box filter): radius whole pixels either
        // side of the middle, and one more on each that counts for outer.
        var variance = deviation * deviation / passes;
        var radius = (int) Math.Floor((Math.Sqrt(12 * variance + 1) - 1) / 2);
        var outer = (2 * radius + 1) * (radius * (radius + 1.0) - 3 * variance) / (6 * (variance - (radius + 1.0) * (radius + 1.0)));

        // What the first passes put past the ends of a line, the last ones bring back part of: of what the first
        // puts there, as far as the last one reaches. A box that covers the line wherever it stands is worked out
        // without that (Wide), or a picture a few pixels across would cost its radius in every row.
        var longest = Math.Max(width, height);
        var line = new float[longest + 2 * Math.Min(radius + 1, longest)];
        var blurred = new float[line.Length];
        long steps = 0;
        for (var channel = 0; channel < channels; channel++)
        {
            for (var row = 0; row < height; row++)
            {
                BlurLine(pixels[(row * width * channels + channel)..], channels, width);
            }

            for (var column = 0; column < width; column++)
            {
                BlurLine(pixels[(column * channels + channel)..], width * channels, height);
            }
        }

        return steps;

        void BlurLine(Span<byte> values, int step, int length)
        {
            steps += length;
            var from = 0;
            while (from < length &&
                   values[from * step] == 0)
            {
                from++;
            }

            if (from == length)
            {
                return;
            }

            if (radius >= length - 1)
            {
                Wide(values, step, length, radius, outer);
                steps += 2 * length;
                return;
            }

            var past = radius + 1;
            var padded = length + 2 * past;
            line.AsSpan(0, padded).Clear();
            for (var index = from; index < length; index++)
            {
                line[past + index] = values[index * step];
            }

            steps += passes * padded;
            for (var pass = 0; pass < passes; pass++)
            {
                Box(line.AsSpan(0, padded), blurred, radius, outer);
                (line, blurred) = (blurred, line);
            }

            for (var index = 0; index < length; index++)
            {
                values[index * step] = (byte) Math.Clamp(line[past + index] + 0.5f, 0, 255);
            }
        }
    }

    // The passes over a line no longer than a box reaches either way. As far from its middle as that, three
    // boxes one after another weigh what they blur by a constant less the square of how far off it is, so what
    // each value comes to is had from the sum of the line, that of its values each times its place, and that of
    // each times its place squared.
    static void Wide(Span<byte> values, int step, int length, int radius, double outer)
    {
        double sum = 0;
        double first = 0;
        double second = 0;
        for (var index = 0; index < length; index++)
        {
            double value = values[index * step];
            sum += value;
            first += value * index;
            second += value * index * index;
        }

        // Each box is one of radius whole pixels either side for all but outer of its weight, and of one more for
        // that: what three of the first weigh their middle by, two and one of the second, and so on.
        double whole = radius;
        var inner = 1 - outer;
        var square = 3 * whole * whole;
        var middle = inner * inner * inner * (square + 3 * whole + 1) +
                     3 * inner * inner * outer * (square + 5 * whole + 1) +
                     3 * inner * outer * outer * (square + 7 * whole + 3) +
                     outer * outer * outer * (square + 9 * whole + 7);
        var weight = 1 / (2 * whole + 1 + 2 * outer);
        weight *= weight * weight;
        for (var index = 0; index < length; index++)
        {
            var value = weight * (middle * sum - ((sum * index - 2 * first) * index + second));
            values[index * step] = (byte) Math.Clamp(value + 0.5, 0, 255);
        }
    }

    static void Box(ReadOnlySpan<float> values, Span<float> blurred, int radius, double outer)
    {
        var length = values.Length;
        var weight = 1 / (2 * radius + 1 + 2 * outer);
        double sum = 0;
        for (var index = 0; index < Math.Min(radius, length); index++)
        {
            sum += values[index];
        }

        for (var index = 0; index < length; index++)
        {
            var entering = index + radius;
            var leaving = index - radius - 1;
            var next = entering + 1 < length ? values[entering + 1] : 0;
            var before = leaving >= 0 ? values[leaving] : 0;
            sum += (entering < length ? values[entering] : 0) - before;
            blurred[index] = (float) ((sum + outer * (before + next)) * weight);
        }
    }
}
