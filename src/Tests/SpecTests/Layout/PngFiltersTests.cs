/// <summary>
/// The five filters <see cref="PngFilters"/> applies at once, whichever way the processor lets it, against
/// each worked out by itself from the PNG specification's own words (section 9).
/// </summary>
public class PngFiltersTests
{
    // Rows either side of a whole vector of sixteen bytes, and one longer than the 255 of them a sum in
    // sixteen bits holds.
    static readonly int[] lengths = [1, 2, 5, 15, 16, 17, 31, 32, 33, 48, 100, 4_100, 9_001];

    [Test]
    [Arguments(1)]
    [Arguments(3)]
    [Arguments(4)]
    public async Task Each_filter_is_the_specifications(int channels)
    {
        var random = new Random(channels);
        var wrong = new List<string>();
        foreach (var length in lengths)
        {
            foreach (var kind in new[] {"any", "near", "edges", "furthest"})
            {
                var previous = Row(random, kind, length, channels);
                var current = Row(random, kind, length, channels);
                if (kind == "near")
                {
                    // Alike enough for the filters to come close to one another.
                    for (var index = channels; index < current.Length; index++)
                    {
                        current[index] = (byte) (previous[index] + random.Next(-1, 2));
                    }
                }

                var (expected, expectedLeast) = Reference(current, previous, channels);

                var filtered = Buffers(length);
                var least = PngFilters.Apply(current, previous, channels, filtered);
                if (least != expectedLeast ||
                    !filtered.Zip(expected).All(_ => _.First.AsSpan().SequenceEqual(_.Second)))
                {
                    wrong.Add($"{kind} {length}: {least} for {expectedLeast}");
                }

                // The same a byte at a time, as a runtime without vectors does it.
                filtered = Buffers(length);
                PngFilters.ApplyBytes(current, previous, channels, filtered, new long[PngFilters.Count], 0);
                if (!filtered.Zip(expected).All(_ => _.First.AsSpan(1).SequenceEqual(_.Second.AsSpan(1))))
                {
                    wrong.Add($"{kind} {length} by bytes");
                }
            }
        }

        await Assert.That(wrong).IsEmpty();
    }

    static byte[][] Buffers(int length) =>
        [.. Enumerable.Range(0, PngFilters.Count).Select(_ => new byte[length + 1])];

    // A row behind the pixel of zeros that stands left of it.
    static byte[] Row(Random random, string kind, int length, int channels)
    {
        var row = new byte[channels + length];
        for (var index = channels; index < row.Length; index++)
        {
            row[index] = kind switch
            {
                "edges" => (byte) random.GetItems([0, 1, 127, 128, 129, 254, 255], 1)[0],
                "furthest" => 128,
                _ => (byte) random.Next(256)
            };
        }

        return row;
    }

    static (byte[][] Filtered, int Least) Reference(byte[] current, byte[] previous, int channels)
    {
        var length = current.Length - channels;
        var filtered = Buffers(length);
        var sums = new long[PngFilters.Count];
        for (var filter = 0; filter < PngFilters.Count; filter++)
        {
            filtered[filter][0] = (byte) filter;
            for (var index = 0; index < length; index++)
            {
                int left = current[index];
                int up = previous[index + channels];
                int upLeft = previous[index];
                int[] nearest = [left, up, upLeft];
                var predicted = filter switch
                {
                    1 => left,
                    2 => up,
                    3 => (left + up) / 2,
                    // The nearest to left + up - upLeft, the first of those as near.
                    4 => nearest.MinBy(_ => Math.Abs(left + up - upLeft - _)),
                    _ => 0
                };
                var value = (byte) (current[index + channels] - predicted);
                filtered[filter][index + 1] = value;
                sums[filter] += Math.Abs((int) (sbyte) value);
            }
        }

        return (filtered, Array.IndexOf(sums, sums.Min()));
    }
}
