using System.Runtime.Intrinsics;

/// <summary>
/// PNG's five row filters, all applied in one pass over the row. Sixteen bytes at a time where the
/// processor has the vectors for it, a byte at a time where it has not and for what is left over: a
/// page is millions of bytes, and five passes of a byte each were half of encoding one.
/// </summary>
static class PngFilters
{
    public const int Count = 5;

    // A lane of the running sums gains at most 256 a step (two bytes of at most 128), so this many steps
    // fit in its sixteen bits.
    const int stepsPerBlock = 255;

    /// <summary>
    /// Filters <paramref name="current"/> into each of <paramref name="filtered"/>, whose first byte is the
    /// filter's number, and returns the number of the one whose bytes, taken as signed, sum to the least:
    /// the measure the PNG specification suggests choosing by. The first is taken of those that tie.
    /// Both rows start with a pixel of zeros, which is what the filters read left of the row.
    /// </summary>
    public static int Apply(ReadOnlySpan<byte> current, ReadOnlySpan<byte> previous, int channels, byte[][] filtered)
    {
        Span<long> sums = stackalloc long[Count];
        sums.Clear();
        var done = Vector128.IsHardwareAccelerated ? ApplyVectors(current, previous, channels, filtered, sums) : 0;
        ApplyBytes(current, previous, channels, filtered, sums, done);

        var least = 0;
        for (var filter = 0; filter < Count; filter++)
        {
            filtered[filter][0] = (byte) filter;
            if (sums[filter] < sums[least])
            {
                least = filter;
            }
        }

        return least;
    }

    // The bytes from `start` on.
    internal static void ApplyBytes(ReadOnlySpan<byte> current, ReadOnlySpan<byte> previous, int channels, byte[][] filtered, Span<long> sums, int start)
    {
        var length = current.Length - channels;
        var rowAbove = previous.Slice(channels, length);
        var row = current.Slice(channels, length);
        var none = filtered[0].AsSpan(1, length);
        var sub = filtered[1].AsSpan(1, length);
        var above = filtered[2].AsSpan(1, length);
        var average = filtered[3].AsSpan(1, length);
        var paeth = filtered[4].AsSpan(1, length);
        for (var index = start; index < length; index++)
        {
            int value = row[index];
            int left = current[index];
            int up = rowAbove[index];
            int upLeft = previous[index];
            sums[0] += Magnitude(none[index] = (byte) value);
            sums[1] += Magnitude(sub[index] = (byte) (value - left));
            sums[2] += Magnitude(above[index] = (byte) (value - up));
            sums[3] += Magnitude(average[index] = (byte) (value - (left + up) / 2));
            sums[4] += Magnitude(paeth[index] = (byte) (value - Paeth(left, up, upLeft)));
        }
    }

    // As many whole vectors as the row holds; returns how many bytes that is.
    static int ApplyVectors(ReadOnlySpan<byte> current, ReadOnlySpan<byte> previous, int channels, byte[][] filtered, Span<long> sums)
    {
        var length = current.Length - channels;
        var none = filtered[0].AsSpan(1, length);
        var sub = filtered[1].AsSpan(1, length);
        var above = filtered[2].AsSpan(1, length);
        var average = filtered[3].AsSpan(1, length);
        var paeth = filtered[4].AsSpan(1, length);
        var index = 0;
        while (index + Vector128<byte>.Count <= length)
        {
            var noneSum = Vector128<ushort>.Zero;
            var subSum = Vector128<ushort>.Zero;
            var aboveSum = Vector128<ushort>.Zero;
            var averageSum = Vector128<ushort>.Zero;
            var paethSum = Vector128<ushort>.Zero;
            for (var step = 0; step < stepsPerBlock && index + Vector128<byte>.Count <= length; step++)
            {
                var value = Vector128.Create(current[(index + channels)..]);
                var left = Vector128.Create(current[index..]);
                var up = Vector128.Create(previous[(index + channels)..]);
                var upLeft = Vector128.Create(previous[index..]);

                noneSum += Store(value, none, index);
                subSum += Store(value - left, sub, index);
                aboveSum += Store(value - up, above, index);

                // Half the sum rounded down, without the ninth bit the sum needs.
                var half = (left & up) + ((left ^ up) >>> 1);
                averageSum += Store(value - half, average, index);
                paethSum += Store(value - Paeth(left, up, upLeft), paeth, index);
                index += Vector128<byte>.Count;
            }

            sums[0] += Total(noneSum);
            sums[1] += Total(subSum);
            sums[2] += Total(aboveSum);
            sums[3] += Total(averageSum);
            sums[4] += Total(paethSum);
        }

        return index;

        static Vector128<ushort> Store(Vector128<byte> bytes, Span<byte> output, int index)
        {
            bytes.CopyTo(output[index..]);

            // A byte's distance from zero taken as signed is the lesser of it and its negation.
            var magnitude = Vector128.Min(bytes, Vector128<byte>.Zero - bytes);
            return Vector128.WidenLower(magnitude) + Vector128.WidenUpper(magnitude);
        }

        static long Total(Vector128<ushort> sum) =>
            Vector128.Sum(Vector128.WidenLower(sum) + Vector128.WidenUpper(sum));
    }

    static int Magnitude(byte value) =>
        value < 128 ? value : 256 - value;

    static int Paeth(int left, int up, int upLeft)
    {
        var estimate = left + up - upLeft;
        var toLeft = Math.Abs(estimate - left);
        var toUp = Math.Abs(estimate - up);
        var toUpLeft = Math.Abs(estimate - upLeft);
        if (toLeft <= toUp &&
            toLeft <= toUpLeft)
        {
            return left;
        }

        if (toUp <= toUpLeft)
        {
            return up;
        }

        return upLeft;
    }

    // The same choice in bytes. The estimate is as far from the left pixel as the one above is from the one
    // above-left, and as far from the one above as the left is from above-left. From above-left it is those
    // two distances added where they lie the same way and their difference where they do not; a sum past 255
    // can stop there, since it is compared only with the two it is made of.
    static Vector128<byte> Paeth(Vector128<byte> left, Vector128<byte> up, Vector128<byte> upLeft)
    {
        var toLeft = Vector128.Max(up, upLeft) - Vector128.Min(up, upLeft);
        var toUp = Vector128.Max(left, upLeft) - Vector128.Min(left, upLeft);
        var opposed = Vector128.LessThan(up, upLeft) ^ Vector128.LessThan(left, upLeft);
        var difference = Vector128.Max(toLeft, toUp) - Vector128.Min(toLeft, toUp);
        var toUpLeft = Vector128.ConditionalSelect(opposed, difference, Vector128.AddSaturate(toLeft, toUp));
        var least = Vector128.Min(Vector128.Min(toLeft, toUp), toUpLeft);
        return Vector128.ConditionalSelect(
            Vector128.Equals(least, toLeft),
            left,
            Vector128.ConditionalSelect(Vector128.Equals(least, toUp), up, upLeft));
    }
}
