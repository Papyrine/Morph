/// <summary>
/// The advances Word draws glyphs at in compatibility mode 15, where they are not the linear advance
/// rounded to the pixel. Word 16 in mode 15 draws each glyph at the hinted width GDI gives for
/// <c>CLEARTYPE_NATURAL_QUALITY</c> (DirectWrite's GDI-natural measuring), and a face whose hinting
/// moves its advances draws some glyphs a pixel wider or narrower than its linear advance rounds to:
/// at 17ppem Century Gothic's i is 4px where 410 units round to 3, its t 6 and its v 10. Read off
/// Word's XPS (2026-11-29): of the glyphs where the two differ, Word drew the hinted width 91 of 91
/// times in agendas-minutes/08 and 92 of 109 in resumes/13, the rounded advance 0 and 17 times. Mode 12
/// does not: agendas-minutes/05 drew the rounded advance 6 times to 3, and the rule there stays
/// (<c>CanonicalParagraphMeasurer.DrawAtWordPixels</c>). Nor does a run that Word sets by the font's
/// OpenType tables (<c>CanonicalParagraphMeasurer.IsDrawnAtHintedWidths</c>).
///
/// <para>The table (<c>Fonts/NaturalWidths.txt.gz</c>) is GDI's, generated on Windows by
/// <c>scripts/word-natural-widths/build.py</c> for every bundled face installed there as the same
/// file, and keyed by the file's <c>head.checkSumAdjustment</c>, so a face that differs from the one
/// measured (another version, another foundry's file of the same name) is not given its widths. It
/// covers Latin text (Basic Latin, Latin-1, Latin Extended-A, general punctuation) at 6 to 100ppem,
/// and holds only the pixels to add to the rounded advance.</para>
/// </summary>
static class NaturalWidths
{
    static readonly Lazy<Dictionary<uint, Face>> faces = new(Load);

    /// <summary>The widths of the face whose <c>head.checkSumAdjustment</c> is <paramref name="checksum"/>, if held.</summary>
    public static Face? For(uint checksum) => faces.Value.GetValueOrDefault(checksum);

    /// <summary>One face's adjustments: by ppem, the pixels to add to each codepoint's rounded advance.</summary>
    public sealed class Face(Dictionary<int, Dictionary<int, int>> byPpem)
    {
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

    static Dictionary<uint, Face> Load()
    {
        var result = new Dictionary<uint, Face>();
        var assembly = typeof(NaturalWidths).Assembly;
        using var stream = assembly.GetManifestResourceStream("NaturalWidths.txt.gz");
        if (stream == null)
        {
            return result;
        }

        using var unzipped = new GZipStream(stream, CompressionMode.Decompress);
        using var reader = new StreamReader(unzipped);
        Dictionary<int, Dictionary<int, int>>? current = null;
        while (reader.ReadLine() is { } line)
        {
            if (line.Length == 0 ||
                line[0] == '#')
            {
                continue;
            }

            var fields = line.Split(' ');
            if (fields[0] == "@")
            {
                current = [];
                result[uint.Parse(fields[1], NumberStyles.HexNumber, CultureInfo.InvariantCulture)] = new(current);
                continue;
            }

            if (current == null)
            {
                continue;
            }

            var codepoints = new Dictionary<int, int>(fields.Length - 1);
            for (var index = 1; index < fields.Length; index++)
            {
                var entry = fields[index];
                var sign = entry.IndexOfAny(['+', '-']);
                var amount = sign + 1 < entry.Length ? int.Parse(entry.AsSpan(sign + 1), CultureInfo.InvariantCulture) : 1;
                codepoints[int.Parse(entry.AsSpan(0, sign), NumberStyles.HexNumber, CultureInfo.InvariantCulture)] =
                    entry[sign] == '+' ? amount : -amount;
            }

            current[int.Parse(fields[0], CultureInfo.InvariantCulture)] = codepoints;
        }

        return result;
    }
}
