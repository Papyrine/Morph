/// <summary>
/// The advances Word draws glyphs at, where they are not the linear advance rounded to the pixel. Word 16
/// draws each glyph at the hinted width GDI gives for <c>CLEARTYPE_NATURAL_QUALITY</c> (DirectWrite's
/// GDI-natural measuring), and a face whose hinting moves its advances draws some glyphs a pixel wider or
/// narrower than its linear advance rounds to: at 17ppem Century Gothic's i is 4px where 410 units round to
/// 3, its t 6 and its v 10. It does in every compatibility mode (probed 2026-12-28 in modes 12, 14 and 15
/// over the 78 bundled faces with such glyphs, at 8 to 14pt: 2,923 of 2,924 glyphs in each), but for a run
/// of mode 15 set by the font's OpenType tables (<c>CanonicalParagraphMeasurer.IsDrawnAtHintedWidths</c>).
/// Where a face's <c>gasp</c> table does not ask for grid fitting Word draws the linear advance, rounded up
/// from 30/64 of a pixel (692 of 692 glyphs of 15 such faces).
///
/// <para>The table (<c>Fonts/NaturalWidths.txt.gz</c>) is DirectWrite's, generated on Windows by
/// <c>scripts/word-natural-widths/build.py</c> from every bundled face's own file, and keyed by the file's
/// <c>head.checkSumAdjustment</c>, so a face that differs from the one measured (another version, another
/// foundry's file of the same name) is not given its widths. It covers Latin text (Basic Latin, Latin-1,
/// Latin Extended-A, general punctuation) at 6 to 100ppem, and holds only the pixels to add to the rounded
/// advance.</para>
/// </summary>
static class NaturalWidths
{
    // Where each face's lines are, by its checksum: a face is read when it is first asked for, since a
    // document has a few and the table all.
    static readonly Lazy<Dictionary<uint, Lazy<Face>>> faces = new(Load);

    /// <summary>The widths of the face whose <c>head.checkSumAdjustment</c> is <paramref name="checksum"/>, if held.</summary>
    public static Face? For(uint checksum) => faces.Value.GetValueOrDefault(checksum)?.Value;

    /// <summary>
    /// The whole pixels Word draws a glyph wide: <paramref name="face"/>'s for a character it was measured
    /// for, else the advance rounded to the pixel, up from 30/64 of one. That is Word's own rule where it
    /// does not hint, and what a hinted width mostly comes to (2,200 of 2,254 glyphs between 30/64 and a
    /// half), so it stands in for a face or a character that was not measured too.
    /// </summary>
    /// <param name="face">The face's hinted widths, null for one that was not measured.</param>
    /// <param name="scaled">The glyph's linear advance, in 64ths of a pixel.</param>
    /// <param name="ppem">The size it is drawn at, in pixels to the em.</param>
    /// <param name="codepoint">The character it draws, null for a glyph the font put together.</param>
    public static long Pixels(Face? face, long scaled, int ppem, int? codepoint)
    {
        if (face != null &&
            face.IsGridFitted(ppem) &&
            codepoint is { } character &&
            Covers(character))
        {
            return (scaled + 32) / 64 + face.Adjustment(ppem, character);
        }

        return (scaled + 34) / 64;
    }

    // The characters the script measures.
    static bool Covers(int codepoint) =>
        codepoint is >= 0x20 and <= 0x17F or >= 0x2000 and <= 0x206F or 0x20AC or 0x2122;

    /// <summary>One face's adjustments: by ppem, the pixels to add to each codepoint's rounded advance.</summary>
    /// <param name="fitted">The first and the last ppem of each run of sizes the face is grid fitted at.</param>
    /// <param name="byPpem">The adjustments.</param>
    public sealed class Face(IReadOnlyList<(int First, int Last)> fitted, Dictionary<int, Dictionary<int, int>> byPpem)
    {
        /// <summary>Whether the face's <c>gasp</c> table asks for grid fitting at <paramref name="ppem"/>; where it does not Word does not hint.</summary>
        public bool IsGridFitted(int ppem) =>
            fitted.Any(_ => ppem >= _.First && ppem <= _.Last);

        /// <summary>The pixels Word draws <paramref name="codepoint"/> wider (or narrower) than its rounded advance at <paramref name="ppem"/>.</summary>
        public int Adjustment(int ppem, int codepoint)
        {
            if (byPpem.TryGetValue(ppem, out var codepoints))
            {
                return codepoints.GetValueOrDefault(codepoint);
            }

            return 0;
        }
    }

    static Dictionary<uint, Lazy<Face>> Load()
    {
        var result = new Dictionary<uint, Lazy<Face>>();
        var assembly = typeof(NaturalWidths).Assembly;
        using var stream = assembly.GetManifestResourceStream("NaturalWidths.txt.gz");
        if (stream == null)
        {
            return result;
        }

        using var unzipped = new GZipStream(stream, CompressionMode.Decompress);
        using var reader = new StreamReader(unzipped);
        List<string>? current = null;
        while (reader.ReadLine() is { } line)
        {
            if (line.Length == 0 ||
                line[0] == '#')
            {
                continue;
            }

            if (line[0] == '@')
            {
                var lines = new List<string>();
                current = lines;
                var fields = line.Split(' ', 4);
                result[uint.Parse(fields[1], NumberStyles.HexNumber, CultureInfo.InvariantCulture)] = new(() => Read(fields[2], lines));
                continue;
            }

            current?.Add(line);
        }

        return result;
    }

    // sizes: the ranges of ppem the face is grid fitted at, "8-100" or "6-12,17-100"
    static Face Read(string sizes, List<string> lines)
    {
        var fitted = sizes
            .Split(',')
            .Select(_ => _.Split('-'))
            .Select(_ => (int.Parse(_[0], CultureInfo.InvariantCulture), int.Parse(_[1], CultureInfo.InvariantCulture)))
            .ToList();
        var byPpem = new Dictionary<int, Dictionary<int, int>>(lines.Count);
        foreach (var line in lines)
        {
            var fields = line.Split(' ');
            var codepoints = new Dictionary<int, int>(fields.Length - 1);
            for (var index = 1; index < fields.Length; index++)
            {
                var entry = fields[index];
                var sign = entry.IndexOfAny(['+', '-']);
                var amount = sign + 1 < entry.Length ? int.Parse(entry.AsSpan(sign + 1), CultureInfo.InvariantCulture) : 1;
                codepoints[int.Parse(entry.AsSpan(0, sign), NumberStyles.HexNumber, CultureInfo.InvariantCulture)] =
                    entry[sign] == '+' ? amount : -amount;
            }

            byPpem[int.Parse(fields[0], CultureInfo.InvariantCulture)] = codepoints;
        }

        return new(fitted, byPpem);
    }
}
