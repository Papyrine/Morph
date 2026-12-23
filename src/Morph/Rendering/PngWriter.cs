using System.Runtime.InteropServices;

/// <summary>
/// Encodes a rendered page as the smallest of the four 8-bit PNG forms its pixels allow, where the
/// backends' own encoders always write 8-bit RGBA:
/// * greyscale when every pixel is an opaque grey — a page of black text on white;
/// * a palette of at most 256 colours — text and flat fills, which most pages are;
/// * RGB when every pixel is opaque;
/// * RGBA otherwise.
/// Every form decodes to the same pixels, so a page reads exactly as before; only the bytes shrink.
/// Rows take PNG's adaptive filter (<see cref="PngFilters"/>, the one of five whose output sums smallest), except a
/// palette's, which the specification advises leaving unfiltered since an index is not a magnitude.
/// The bit depth stays 8 throughout, as every decoder handles it.
/// </summary>
static class PngWriter
{
    static readonly byte[] signature = [137, 80, 78, 71, 13, 10, 26, 10];
    static readonly uint[][] crcTables = BuildCrcTables();
    const uint opaqueBlack = 0xFF000000;

    // One below zlib's default, which deflating took most of an encoding at. Over 133 pages of the Word
    // corpus this one takes about three fifths of the time and writes files 0.2% larger at the median and
    // 2.8% at the most; the level below it is quicker again, but some pages grow by 6%.
    static readonly ZLibCompressionOptions compression = new()
    {
        CompressionLevel = 5
    };

    /// <summary>
    /// Writes the pixels as a PNG. <paramref name="rgba"/> holds <paramref name="height"/> rows of
    /// <paramref name="width"/> RGBA pixels, <paramref name="stride"/> bytes apart. Opaque pixels are the
    /// same premultiplied or not; a translucent page is taken as straight alpha.
    /// </summary>
    public static void Write(Stream output, ReadOnlySpan<byte> rgba, int width, int height, int stride)
    {
        var (opaque, grey) = Analyse(rgba, width, height, stride);
        var palette = opaque && !grey ? Palette(rgba, width, height, stride) : null;

        byte colourType;
        int channels;
        if (opaque && grey)
        {
            colourType = 0;
            channels = 1;
        }
        else if (palette != null)
        {
            colourType = 3;
            channels = 1;
        }
        else if (opaque)
        {
            colourType = 2;
            channels = 3;
        }
        else
        {
            colourType = 6;
            channels = 4;
        }

        output.Write(signature);

        Span<byte> header = stackalloc byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, width);
        BinaryPrimitives.WriteInt32BigEndian(header[4..], height);
        header[8] = 8;
        header[9] = colourType;
        WriteChunk(output, "IHDR"u8, header);

        if (palette is var (colours, _))
        {
            var entries = new byte[colours.Count * 3];
            for (var index = 0; index < colours.Count; index++)
            {
                entries[index * 3] = (byte) colours[index];
                entries[index * 3 + 1] = (byte) (colours[index] >> 8);
                entries[index * 3 + 2] = (byte) (colours[index] >> 16);
            }

            WriteChunk(output, "PLTE"u8, entries);
        }

        using var compressed = new MemoryStream();
        using (var zlib = new ZLibStream(compressed, compression, leaveOpen: true))
        {
            if (palette is var (_, indices))
            {
                var line = new byte[width + 1];
                for (var y = 0; y < height; y++)
                {
                    indices.AsSpan(y * width, width).CopyTo(line.AsSpan(1));
                    zlib.Write(line);
                }
            }
            else
            {
                WriteFiltered(zlib, rgba, width, height, stride, channels);
            }
        }

        WriteChunk(output, "IDAT"u8, compressed.GetBuffer().AsSpan(0, (int) compressed.Length));
        WriteChunk(output, "IEND"u8, []);
    }

    static void WriteFiltered(ZLibStream zlib, ReadOnlySpan<byte> rgba, int width, int height, int stride, int channels)
    {
        var rowLength = width * channels;

        // A pixel of zeros stands left of each row, for the filters to read there (PngFilters.Apply).
        var previous = new byte[channels + rowLength];
        var current = new byte[channels + rowLength];
        var blank = new byte[rowLength + 1];
        var filtered = new byte[PngFilters.Count][];
        for (var filter = 0; filter < filtered.Length; filter++)
        {
            filtered[filter] = new byte[rowLength + 1];
        }

        for (var y = 0; y < height; y++)
        {
            // A row the same as the one above filters to all zeros under Up, the least any filter
            // can sum to, and the adaptive choice takes the first filter that reaches it: None when
            // the row is itself all zeros (its raw bytes are then the same zeros), Up otherwise. Most
            // of a page is such rows: its margins, and the whole of a page with nothing on it.
            if (IsRepeated(rgba, width, stride, y))
            {
                blank[0] = previous.AsSpan().IndexOfAnyExcept((byte) 0) < 0 ? (byte) 0 : (byte) 2;
                zlib.Write(blank);
                continue;
            }

            Pack(rgba.Slice(y * stride, width * 4), current.AsSpan(channels), channels);
            zlib.Write(filtered[PngFilters.Apply(current, previous, channels, filtered)]);
            (previous, current) = (current, previous);
        }
    }

    // Whether every pixel is opaque, and whether every one is a grey.
    static (bool Opaque, bool Grey) Analyse(ReadOnlySpan<byte> rgba, int width, int height, int stride)
    {
        var grey = true;
        for (var y = 0; y < height; y++)
        {
            if (IsRepeated(rgba, width, stride, y))
            {
                continue;
            }

            foreach (var pixel in Row(rgba, width, stride, y))
            {
                if (pixel < opaqueBlack)
                {
                    return (false, false);
                }

                // Red against green, and green against blue.
                grey &= ((pixel ^ pixel >> 8) & 0xFFFF) == 0;
            }
        }

        return (true, grey);
    }

    // The colours of an opaque page in the order they are met, as pixels, and each pixel's index into them
    // in reading order. Null once there are more than 256.
    static (List<uint> Colours, byte[] Indices)? Palette(ReadOnlySpan<byte> rgba, int width, int height, int stride)
    {
        var colours = new List<uint>();
        var lookup = new Dictionary<uint, byte>();
        var indices = new byte[width * height];

        // No opaque pixel is zero.
        var last = 0u;
        byte lastIndex = 0;
        for (var y = 0; y < height; y++)
        {
            var row = Row(rgba, width, stride, y);
            var line = indices.AsSpan(y * width, width);

            // A row the same as the one above has its indices.
            if (IsRepeated(rgba, width, stride, y))
            {
                indices.AsSpan((y - 1) * width, width).CopyTo(line);
                continue;
            }

            for (var x = 0; x < row.Length; x++)
            {
                var pixel = row[x];
                if (pixel != last)
                {
                    if (!lookup.TryGetValue(pixel, out lastIndex))
                    {
                        if (colours.Count == 256)
                        {
                            return null;
                        }

                        lastIndex = (byte) colours.Count;
                        lookup[pixel] = lastIndex;
                        colours.Add(pixel);
                    }

                    last = pixel;
                }

                line[x] = lastIndex;
            }
        }

        return (colours, indices);
    }

    // Whether a row is the one above again, as most of a page's are: its margins and its flat fills.
    static bool IsRepeated(ReadOnlySpan<byte> rgba, int width, int stride, int y) =>
        y > 0 &&
        rgba.Slice(y * stride, width * 4).SequenceEqual(rgba.Slice((y - 1) * stride, width * 4));

    // A row's pixels: red in the low byte, alpha in the high one.
    static ReadOnlySpan<uint> Row(ReadOnlySpan<byte> rgba, int width, int stride, int y) =>
        MemoryMarshal.Cast<byte, uint>(rgba.Slice(y * stride, width * 4));

    static void Pack(ReadOnlySpan<byte> row, Span<byte> packed, int channels)
    {
        switch (channels)
        {
            case 1:
                for (var x = 0; x < packed.Length; x++)
                {
                    packed[x] = row[x * 4];
                }

                break;
            case 3:
                for (int from = 0, to = 0; to < packed.Length; from += 4, to += 3)
                {
                    packed[to] = row[from];
                    packed[to + 1] = row[from + 1];
                    packed[to + 2] = row[from + 2];
                }

                break;
            default:
                row.CopyTo(packed);
                break;
        }
    }

    static void WriteChunk(Stream output, ReadOnlySpan<byte> type, ReadOnlySpan<byte> data)
    {
        Span<byte> length = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(length, data.Length);
        output.Write(length);
        output.Write(type);
        output.Write(data);

        var crc = Crc(Crc(uint.MaxValue, type), data) ^ uint.MaxValue;
        Span<byte> check = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(check, crc);
        output.Write(check);
    }

    // Eight bytes at a step, a table to each: a byte at a time took as long as filtering the page does.
    static uint Crc(uint crc, ReadOnlySpan<byte> data)
    {
        var tables = crcTables;
        while (data.Length >= 8)
        {
            var low = crc ^ BinaryPrimitives.ReadUInt32LittleEndian(data);
            var high = BinaryPrimitives.ReadUInt32LittleEndian(data[4..]);
            crc = tables[7][low & 0xFF] ^
                  tables[6][low >> 8 & 0xFF] ^
                  tables[5][low >> 16 & 0xFF] ^
                  tables[4][low >> 24] ^
                  tables[3][high & 0xFF] ^
                  tables[2][high >> 8 & 0xFF] ^
                  tables[1][high >> 16 & 0xFF] ^
                  tables[0][high >> 24];
            data = data[8..];
        }

        foreach (var value in data)
        {
            crc = tables[0][(crc ^ value) & 0xFF] ^ (crc >> 8);
        }

        return crc;
    }

    // The first table is a byte's own, and each of the rest that byte's with one more zero byte after it.
    static uint[][] BuildCrcTables()
    {
        var tables = new uint[8][];
        for (var table = 0; table < tables.Length; table++)
        {
            tables[table] = new uint[256];
            for (uint value = 0; value < 256; value++)
            {
                var crc = table == 0 ? value : tables[table - 1][value];
                for (var bit = 0; bit < 8; bit++)
                {
                    crc = (crc & 1) != 0 ? 0xEDB88320 ^ (crc >> 1) : crc >> 1;
                }

                tables[table][value] = crc;
            }
        }

        return tables;
    }
}
