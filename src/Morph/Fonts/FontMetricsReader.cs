/// <summary>
/// Reads the OpenType metric tables a font declares — <c>head</c>, <c>hhea</c> (line metrics) and
/// <c>maxp</c>/<c>hmtx</c>/<c>cmap</c> (glyph advances) — backend-independently, as the canonical
/// metric source for the layout engine (<c>docs/layout-engine.md</c>). It uses the same
/// random-access table-directory parsing as <see cref="OpenTypeReader"/>; that reader pulls the
/// <c>name</c>/<c>OS/2</c> strings resolution needs, this one pulls the numbers layout needs.
/// </summary>
static class FontMetricsReader
{
    // TrueType outlines
    const uint ttfMagic = 0x00010000;

    // 'OTTO' — CFF outlines
    const uint otfMagic = 0x4F54544F;

    // 'true' — older Apple TrueType
    const uint trueMagic = 0x74727565;

    // 'ttcf' — TrueType Collection
    const uint ttcMagic = 0x74746366;

    // 'head'
    const uint headTag = 0x68656164;

    // 'hhea'
    const uint hheaTag = 0x68686561;

    // 'hmtx'
    const uint hmtxTag = 0x686D7478;

    // 'cmap'
    const uint cmapTag = 0x636D6170;

    // 'OS/2'
    const uint os2Tag = 0x4F532F32;

    // 'GPOS'
    const uint gposTag = 0x47504F53;

    const uint gsubTag = 0x47535542;

    // 'fvar'
    const uint fvarTag = 0x66766172;

    // 'VDMX'
    const uint vdmxTag = 0x56444D58;

    // Safety bound on the eagerly-expanded codepoint→glyph map, so a malformed cmap claiming a
    // group spanning the whole Unicode range can't allocate unbounded memory. Far above any real
    // font's mapped-codepoint count.
    const int maxCmapEntries = 200_000;

    /// <summary>Reads face <paramref name="faceIndex"/> (0 for a single-face file) of the font at <paramref name="path"/>.</summary>
    public static FontMetrics? Read(string path, int faceIndex = 0)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return Read(stream, faceIndex);
    }

    /// <summary>
    /// Reads face <paramref name="faceIndex"/> from <paramref name="stream"/> (0 for a single-face
    /// ttf/otf; the collection member for a ttc). Returns null when the stream is not sfnt, the face
    /// index is out of range, or the <c>head</c>/<c>hhea</c> tables are missing or malformed. Advance
    /// data is best-effort: a missing or malformed <c>maxp</c>/<c>hmtx</c>/<c>cmap</c> leaves the line
    /// metrics valid and the advance data empty. The stream must be seekable and is left open.
    /// </summary>
    public static FontMetrics? Read(Stream stream, int faceIndex = 0)
    {
        if (ReadDirectory(stream, faceIndex) is not { } tables)
        {
            return null;
        }

        if (!tables.TryGetValue(headTag, out var head) ||
            !tables.TryGetValue(hheaTag, out var hhea))
        {
            return null;
        }

        // head: unitsPerEm is a uint16 at offset 18.
        var headBytes = new byte[20];
        if (!TryReadExactAt(stream, head.Offset, headBytes))
        {
            return null;
        }

        var unitsPerEm = BinaryPrimitives.ReadUInt16BigEndian(headBytes.AsSpan(18, 2));
        if (unitsPerEm == 0)
        {
            return null;
        }

        // hhea: ascender (int16 @4), descender (int16 @6), lineGap (int16 @8), numberOfHMetrics (uint16 @34).
        var hheaBytes = new byte[36];
        if (!TryReadExactAt(stream, hhea.Offset, hheaBytes))
        {
            return null;
        }

        var numberOfHMetrics = BinaryPrimitives.ReadUInt16BigEndian(hheaBytes.AsSpan(34, 2));
        var os2 = ReadOs2(stream, tables);
        var glyphs = ReadCmap(stream, tables);
        var gsub = ReadGsub(stream, tables);

        return new()
        {
            UnitsPerEm = unitsPerEm,
            Ascender = BinaryPrimitives.ReadInt16BigEndian(hheaBytes.AsSpan(4, 2)),
            Descender = BinaryPrimitives.ReadInt16BigEndian(hheaBytes.AsSpan(6, 2)),
            LineGap = BinaryPrimitives.ReadInt16BigEndian(hheaBytes.AsSpan(8, 2)),
            WinAscent = os2.WinAscent,
            WinDescent = os2.WinDescent,
            TypoAscender = os2.TypoAscender,
            TypoDescender = os2.TypoDescender,
            TypoLineGap = os2.TypoLineGap,
            UseTypoMetrics = os2.UseTypoMetrics,
            Weight = os2.Weight,
            Kind = os2.Kind,
            IsVariable = tables.ContainsKey(fvarTag),
            StrikeoutPosition = os2.StrikeoutPosition,
            StrikeoutSize = os2.StrikeoutSize,
            EastAsian = os2.EastAsian,
            PixelExtents = ReadVdmx(stream, tables),
            // head: checkSumAdjustment is a uint32 at offset 8, the file's own fingerprint
            NaturalWidths = NaturalWidths.For(BinaryPrimitives.ReadUInt32BigEndian(headBytes.AsSpan(8, 4))),

            AdvanceWidths = ReadAdvanceWidths(stream, tables, numberOfHMetrics),
            GlyphForCodepoint = glyphs,
            HasAscii = Enumerable.Range(0x20, 0x7F - 0x20).All(glyphs.ContainsKey),
            KernPairs = ReadKernPairs(stream, tables),
            Ligatures = ReadLigatures(gsub, "liga"u8),
            // A font with the skin tones and the joiner is one that draws emoji.
            Compositions = glyphs.ContainsKey(0x1F3FB) && glyphs.ContainsKey(0x200D) ? ReadLigatures(gsub, "ccmp"u8) : null
        };
    }

    /// <summary>
    /// The characters face <paramref name="faceIndex"/> of the font at <paramref name="path"/> has, as the
    /// first and last of each unbroken stretch in order; empty for a file that cannot be read. Only the
    /// <c>cmap</c> is read, for a search through every font there is
    /// (<see cref="FontFileCache.FamiliesWith"/>).
    /// </summary>
    public static (int First, int Last)[] ReadCoverage(string path, int faceIndex)
    {
        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            if (ReadDirectory(stream, faceIndex) is not { } tables)
            {
                return [];
            }

            var codepoints = ReadCmap(stream, tables).Keys.ToArray();
            Array.Sort(codepoints);
            var stretches = new List<(int First, int Last)>();
            foreach (var codepoint in codepoints)
            {
                if (stretches.Count > 0 &&
                    stretches[^1].Last == codepoint - 1)
                {
                    stretches[^1] = (stretches[^1].First, codepoint);
                }
                else
                {
                    stretches.Add((codepoint, codepoint));
                }
            }

            return [.. stretches];
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or IndexOutOfRangeException)
        {
            return [];
        }
    }

    /// <summary>
    /// The table directory of face <paramref name="faceIndex"/>: each table's offset and length by
    /// tag. Null when the stream is not sfnt or the face index is out of range.
    /// </summary>
    internal static Dictionary<uint, (long Offset, int Length)>? ReadDirectory(Stream stream, int faceIndex)
    {
        var header = new byte[12];
        if (!TryReadExactAt(stream, 0, header))
        {
            return null;
        }

        var sig = BinaryPrimitives.ReadUInt32BigEndian(header);

        long sfntOffset;
        if (sig == ttcMagic)
        {
            var numFonts = BinaryPrimitives.ReadUInt32BigEndian(header.AsSpan(8, 4));
            if (faceIndex < 0 || (uint) faceIndex >= numFonts || numFonts > 0x10000)
            {
                return null;
            }

            var offsetBytes = new byte[4];
            if (!TryReadExactAt(stream, 12 + faceIndex * 4, offsetBytes))
            {
                return null;
            }

            sfntOffset = BinaryPrimitives.ReadUInt32BigEndian(offsetBytes);
            if (!TryReadExactAt(stream, sfntOffset, header))
            {
                return null;
            }

            sig = BinaryPrimitives.ReadUInt32BigEndian(header);
        }
        else
        {
            sfntOffset = 0;
        }

        if (sig is not (ttfMagic or otfMagic or trueMagic))
        {
            return null;
        }

        var numTables = BinaryPrimitives.ReadUInt16BigEndian(header.AsSpan(4, 2));
        if (numTables == 0)
        {
            return null;
        }

        var directory = new byte[numTables * 16];
        if (!TryReadExactAt(stream, sfntOffset + 12, directory))
        {
            return null;
        }

        var tables = new Dictionary<uint, (long Offset, int Length)>();
        for (var i = 0; i < numTables; i++)
        {
            var recordPos = i * 16;
            var tag = BinaryPrimitives.ReadUInt32BigEndian(directory.AsSpan(recordPos, 4));
            var off = BinaryPrimitives.ReadUInt32BigEndian(directory.AsSpan(recordPos + 8, 4));
            var len = BinaryPrimitives.ReadUInt32BigEndian(directory.AsSpan(recordPos + 12, 4));
            tables[tag] = (off, (int) len);
        }

        return tables;
    }

    /// <summary>
    /// Reads the GPOS <c>kern</c>-feature pair kerning (<see cref="GposKernTable"/>). Null when the
    /// font has no GPOS table or no usable pair data — kerning is then simply unavailable, which is
    /// also the correct rendering for a font Word cannot kern.
    /// </summary>
    static GposKernTable? ReadKernPairs(Stream stream, Dictionary<uint, (long Offset, int Length)> tables)
    {
        if (!tables.TryGetValue(gposTag, out var gpos) || gpos.Length < 10)
        {
            return null;
        }

        var bytes = new byte[gpos.Length];
        if (!TryReadExactAt(stream, gpos.Offset, bytes))
        {
            return null;
        }

        try
        {
            return GposKernTable.Read(bytes);
        }
        catch (ArgumentOutOfRangeException)
        {
            // a malformed GPOS loses kerning, not the font
            return null;
        }
        catch (IndexOutOfRangeException)
        {
            return null;
        }
    }

    static byte[]? ReadGsub(Stream stream, Dictionary<uint, (long Offset, int Length)> tables)
    {
        if (!tables.TryGetValue(gsubTag, out var gsub) || gsub.Length < 10)
        {
            return null;
        }

        var bytes = new byte[gsub.Length];
        if (!TryReadExactAt(stream, gsub.Offset, bytes))
        {
            return null;
        }

        return bytes;
    }

    /// <summary>
    /// Reads the ligatures of one GSUB feature (<see cref="GsubLigatureTable"/>). Null when the font has
    /// none, or its GSUB cannot be read.
    /// </summary>
    static GsubLigatureTable? ReadLigatures(byte[]? gsub, ReadOnlySpan<byte> feature)
    {
        if (gsub == null)
        {
            return null;
        }

        try
        {
            return GsubLigatureTable.Read(gsub, feature);
        }
        catch (ArgumentOutOfRangeException)
        {
            // a malformed GSUB loses ligatures, not the font
            return null;
        }
        catch (IndexOutOfRangeException)
        {
            return null;
        }
    }

    /// <summary>
    /// Reads the <c>hmtx</c> advance widths — one uint16 per glyph for the first
    /// <paramref name="numberOfHMetrics"/> glyphs (each 4-byte record is advanceWidth + leftSideBearing;
    /// only the advance is kept). Empty on any malformation.
    /// </summary>
    static ushort[] ReadAdvanceWidths(Stream stream, Dictionary<uint, (long Offset, int Length)> tables, int numberOfHMetrics)
    {
        if (numberOfHMetrics == 0 || !tables.TryGetValue(hmtxTag, out var hmtx))
        {
            return [];
        }

        var needed = numberOfHMetrics * 4;
        var bytes = new byte[needed];
        if (hmtx.Length < needed || !TryReadExactAt(stream, hmtx.Offset, bytes))
        {
            return [];
        }

        var advances = new ushort[numberOfHMetrics];
        for (var i = 0; i < numberOfHMetrics; i++)
        {
            advances[i] = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(i * 4, 2));
        }

        return advances;
    }

    /// <summary>
    /// Reads the <c>OS/2</c> fields the baseline and line pitch need, in one pass: <c>fsSelection</c>
    /// (uint16 at offset 62, bit 7 = USE_TYPO_METRICS), the typographic trio <c>sTypoAscender</c> /
    /// <c>sTypoDescender</c> / <c>sTypoLineGap</c> (int16 at offsets 68/70/72) and the Windows pair
    /// <c>usWinAscent</c> / <c>usWinDescent</c> (uint16 at offsets 74/76) — all present from table
    /// version 0 onwards — plus the strikethrough stroke <c>yStrikeoutSize</c> / <c>yStrikeoutPosition</c>
    /// (int16 at offsets 26/28), which the footnote separator rule is drawn as. Which set drives the
    /// baseline is the flag's call (<see cref="FontMetrics.BaselineAscentUnits"/>); which drives the line
    /// pitch is <see cref="FontMetrics.LineBoxUnits"/>'s. Zeros when the font declares no <c>OS/2</c>
    /// table or a truncated one, which the model treats as "fall back to hhea".
    /// </summary>
    static (int WinAscent, int WinDescent, int TypoAscender, int TypoDescender, int TypoLineGap, bool UseTypoMetrics, int StrikeoutPosition, int StrikeoutSize, bool EastAsian, int Weight, FontKind Kind) ReadOs2(Stream stream, Dictionary<uint, (long Offset, int Length)> tables)
    {
        if (!tables.TryGetValue(os2Tag, out var os2) || os2.Length < 78)
        {
            return (0, 0, 0, 0, 0, false, 0, 0, false, 0, FontKind.Serif);
        }

        // ulCodePageRange1 (uint32 at offset 78) arrived with table version 1.
        var bytes = new byte[os2.Length >= 82 ? 82 : 78];
        if (!TryReadExactAt(stream, os2.Offset, bytes))
        {
            return (0, 0, 0, 0, 0, false, 0, 0, false, 0, FontKind.Serif);
        }

        var fsSelection = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(62, 2));
        var version = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(0, 2));
        var codePages = version >= 1 &&
                        bytes.Length >= 82
            ? BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(78, 4))
            : 0u;
        var eastAsian = (codePages & eastAsianCodePages) != 0;
        return (
            BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(74, 2)),
            BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(76, 2)),
            BinaryPrimitives.ReadInt16BigEndian(bytes.AsSpan(68, 2)),
            BinaryPrimitives.ReadInt16BigEndian(bytes.AsSpan(70, 2)),
            BinaryPrimitives.ReadInt16BigEndian(bytes.AsSpan(72, 2)),
            (fsSelection & 0x80) != 0,
            BinaryPrimitives.ReadInt16BigEndian(bytes.AsSpan(28, 2)),
            BinaryPrimitives.ReadInt16BigEndian(bytes.AsSpan(26, 2)),
            eastAsian,
            BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(4, 2)),
            KindOf(bytes.AsSpan(32, 10), eastAsian));
    }

    // OS/2.panose, ten bytes from offset 32. Only a Latin text face (family type 2) is anything but serif:
    // its serif style 11 to 15 is a face without serifs, its proportion 9 one of a single width. MS Gothic
    // and MS Mincho have that proportion too, and Word goes by their serifs.
    static FontKind KindOf(ReadOnlySpan<byte> panose, bool eastAsian)
    {
        if (panose[0] != 2)
        {
            return FontKind.Serif;
        }

        if (panose[3] == 9 &&
            !eastAsian)
        {
            return FontKind.Fixed;
        }

        return panose[1] is >= 11 and <= 15 ? FontKind.Sans : FontKind.Serif;
    }

    // OS/2.ulCodePageRange1 bits 17 to 21: JIS, simplified Chinese (GB2312), Korean Wansung,
    // traditional Chinese (Big5) and Korean Johab.
    const uint eastAsianCodePages = 0b11111u << 17;

    /// <summary>
    /// The <c>VDMX</c> group GDI takes its ascent and descent from: per ppem, the hinted
    /// <c>yMax</c> and <c>-yMin</c> in whole pixels. Only a group for the Windows ANSI character set
    /// (<c>bCharSet</c> 1) whose ratio covers a square pixel counts — Tahoma and Avenir Next LT Pro
    /// carry a <c>bCharSet</c> 0 group that GDI ignores, and scaling their <c>usWin*</c> values is
    /// what it does instead. Checked against <c>GetTextMetrics</c> for 20 faces at every ppem from 6
    /// to 130 (2026-11-20): ascent and descent agree on all 2,500. Null when the font has no such
    /// group.
    /// </summary>
    static Dictionary<int, (int Ascent, int Descent)>? ReadVdmx(Stream stream, Dictionary<uint, (long Offset, int Length)> tables)
    {
        if (!tables.TryGetValue(vdmxTag, out var vdmx) || vdmx.Length < 6)
        {
            return null;
        }

        var bytes = new byte[vdmx.Length];
        if (!TryReadExactAt(stream, vdmx.Offset, bytes))
        {
            return null;
        }

        var span = bytes.AsSpan();
        var ratios = BinaryPrimitives.ReadUInt16BigEndian(span[4..]);
        var offsets = 6 + 4 * ratios;
        if (offsets + 2 * ratios > span.Length)
        {
            return null;
        }

        for (var i = 0; i < ratios; i++)
        {
            var charSet = span[6 + 4 * i];
            var xRatio = span[7 + 4 * i];
            var yStart = span[8 + 4 * i];
            var yEnd = span[9 + 4 * i];
            if (charSet != 1 ||
                xRatio != 0 && (yStart > xRatio || xRatio > yEnd))
            {
                continue;
            }

            var group = BinaryPrimitives.ReadUInt16BigEndian(span[(offsets + 2 * i)..]);
            if (group + 4 > span.Length)
            {
                return null;
            }

            var records = BinaryPrimitives.ReadUInt16BigEndian(span[group..]);
            var result = new Dictionary<int, (int Ascent, int Descent)>(records);
            for (var k = 0; k < records; k++)
            {
                var at = group + 4 + 6 * k;
                if (at + 6 > span.Length)
                {
                    break;
                }

                result[BinaryPrimitives.ReadUInt16BigEndian(span[at..])] = (
                    BinaryPrimitives.ReadInt16BigEndian(span[(at + 2)..]),
                    -BinaryPrimitives.ReadInt16BigEndian(span[(at + 4)..]));
            }

            return result;
        }

        return null;
    }

    /// <summary>
    /// Reads the <c>cmap</c> table, selects the best Unicode subtable, and expands it to a
    /// codepoint→glyph map. Prefers a Windows UCS-4 (3,10) or BMP (3,1) subtable, then any Unicode
    /// (platform 0). Formats 4 and 12 are supported; anything else yields an empty map.
    /// </summary>
    static Dictionary<int, ushort> ReadCmap(Stream stream, Dictionary<uint, (long Offset, int Length)> tables)
    {
        var result = new Dictionary<int, ushort>();
        if (!tables.TryGetValue(cmapTag, out var cmap) || cmap.Length < 4)
        {
            return result;
        }

        var bytes = new byte[cmap.Length];
        if (!TryReadExactAt(stream, cmap.Offset, bytes))
        {
            return result;
        }

        var numSubtables = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(2, 2));
        long bestOffset = -1;
        var bestScore = -1;
        for (var i = 0; i < numSubtables; i++)
        {
            var recordPos = 4 + i * 8;
            if (recordPos + 8 > bytes.Length)
            {
                break;
            }

            var platform = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(recordPos, 2));
            var encoding = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(recordPos + 2, 2));
            var subtableOffset = BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(recordPos + 4, 4));

            // Score Unicode subtables; higher is better. Windows UCS-4 outranks Windows BMP, which
            // outranks the Unicode platform, matching what SkiaSharp / SixLabors pick. A symbol font
            // (Wingdings, Symbol) has only a Windows Symbol subtable, keyed in the F000–F0FF block,
            // which is how a w:sym names its glyphs; a font with a Unicode subtable never reads it.
            var score = (platform, encoding) switch
            {
                (3, 10) => 4,
                (3, 1) => 3,
                (0, _) => 2,
                (3, 0) => 1,
                _ => -1
            };
            if (score > bestScore &&
                subtableOffset < (uint) bytes.Length)
            {
                bestScore = score;
                bestOffset = subtableOffset;
            }
        }

        if (bestOffset < 0 || bestOffset + 2 > bytes.Length)
        {
            return result;
        }

        var format = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan((int) bestOffset, 2));
        if (format == 4)
        {
            ExpandFormat4(bytes, (int) bestOffset, result);
        }
        else if (format == 12)
        {
            ExpandFormat12(bytes, (int) bestOffset, result);
        }

        return result;
    }

    /// <summary>Expands a format-4 (segment-mapped BMP) cmap subtable into <paramref name="map"/>.</summary>
    static void ExpandFormat4(byte[] bytes, int subtable, Dictionary<int, ushort> map)
    {
        var segCountX2 = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(subtable + 6, 2));
        var segCount = segCountX2 / 2;
        var endCodes = subtable + 14;
        // + reservedPad
        var startCodes = endCodes + segCountX2 + 2;
        var idDeltas = startCodes + segCountX2;
        var idRangeOffsets = idDeltas + segCountX2;
        if (idRangeOffsets + segCountX2 > bytes.Length)
        {
            return;
        }

        for (var seg = 0; seg < segCount; seg++)
        {
            int end = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(endCodes + seg * 2, 2));
            int start = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(startCodes + seg * 2, 2));
            var delta = BinaryPrimitives.ReadInt16BigEndian(bytes.AsSpan(idDeltas + seg * 2, 2));
            var rangeOffsetPos = idRangeOffsets + seg * 2;
            int rangeOffset = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(rangeOffsetPos, 2));

            if (start > end || start == 0xFFFF)
            {
                // the required 0xFFFF sentinel segment maps nothing
                continue;
            }

            for (var code = start; code <= end; code++)
            {
                ushort glyph;
                if (rangeOffset == 0)
                {
                    glyph = (ushort) ((code + delta) & 0xFFFF);
                }
                else
                {
                    // OpenType's glyph-index indirection: the address is relative to the position of
                    // this segment's idRangeOffset entry.
                    var glyphAddr = rangeOffsetPos + rangeOffset + (code - start) * 2;
                    if (glyphAddr + 2 > bytes.Length)
                    {
                        continue;
                    }

                    var raw = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(glyphAddr, 2));
                    glyph = raw == 0 ? (ushort) 0 : (ushort) ((raw + delta) & 0xFFFF);
                }

                if (glyph != 0)
                {
                    map[code] = glyph;
                    if (map.Count >= maxCmapEntries)
                    {
                        return;
                    }
                }
            }
        }
    }

    /// <summary>Expands a format-12 (segmented-coverage, full-Unicode) cmap subtable into <paramref name="map"/>.</summary>
    static void ExpandFormat12(byte[] bytes, int subtable, Dictionary<int, ushort> map)
    {
        if (subtable + 16 > bytes.Length)
        {
            return;
        }

        var numGroups = BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(subtable + 12, 4));
        var groups = subtable + 16;
        for (uint g = 0; g < numGroups; g++)
        {
            var recordPos = groups + (int) g * 12;
            if (recordPos + 12 > bytes.Length)
            {
                return;
            }

            var start = BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(recordPos, 4));
            var end = BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(recordPos + 4, 4));
            var startGlyph = BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(recordPos + 8, 4));
            if (start > end)
            {
                continue;
            }

            for (var code = start; code <= end; code++)
            {
                var glyph = startGlyph + (code - start);
                if (glyph is > 0 and <= 0xFFFF)
                {
                    map[(int) code] = (ushort) glyph;
                    if (map.Count >= maxCmapEntries)
                    {
                        return;
                    }
                }

                if (code == 0xFFFFFFFF)
                {
                    // guard the unsigned wrap at the top of the range
                    break;
                }
            }
        }
    }

    internal static bool TryReadExactAt(Stream stream, long position, byte[] buffer)
    {
        if (position < 0 || position + buffer.Length > stream.Length)
        {
            return false;
        }

        stream.Position = position;
        try
        {
            stream.ReadExactly(buffer);
            return true;
        }
        catch (EndOfStreamException)
        {
            return false;
        }
    }
}
