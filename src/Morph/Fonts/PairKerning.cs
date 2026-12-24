using System.Numerics;

/// <summary>
/// A font's pair kerning: the design units each pair of glyphs adjusts the first one's advance by, read
/// as Word reads it (all of it measured in Word 16, 2026-12-24, ten pairs of 24pt with <c>w:kern</c> off
/// and on, against sums over the fonts' own tables; within a pixel of them on every font named here).
/// Backend-independent, like every metric the layout engine reads (<see cref="FontMetrics"/>); what is
/// made of the units is <see cref="CanonicalTextMeasurer"/>'s.
///
/// <para>The text's script picks the <c>GPOS</c> lookups: <c>kern</c>-feature PairPos subtables, extension
/// wrappers included, of that script or else of the default one. Aptos keeps Cyrillic and Greek pairs in
/// lookups of their own, which Word takes, and Calibri's -160 for <c>",</c> is a Hebrew one, which Word
/// leaves alone in Latin text. In each lookup the first subtable that has the pair answers, with zero as
/// with anything else: Bahnschrift's exact pairs say 0 for <c>PY</c>, <c>KW</c> and <c>SJ</c>, whose
/// classes after them say 60, 40 and -40, and Word moves them by nothing. The lookups' answers add up:
/// Word takes Segoe Script's <c>0,</c> in by its -246 and its -123.</para>
///
/// <para>Where the script has no <c>kern</c> feature the older <c>kern</c> table is used, as in Garamond,
/// Gill Sans MT and Franklin Gothic, which have nothing else, and in Tahoma, whose <c>GPOS</c> kerns
/// Arabic alone. Where it has one the table is ignored: Segoe UI's has 27 units for <c>At</c>, and Word
/// moves it by none. A run that asks for a typographic feature is never kerned by the table
/// (<see cref="OpenTypeOnly"/>).</para>
///
/// <para>Class subtables are kept as class matrices rather than expanded: Calibri's expansion is ~350k
/// pairs. Chained and contextual kerning is left out.</para>
/// </summary>
sealed class PairKerning
{
    // Word passes over a kern subtable that a signed sixteen-bit length cannot hold: Segoe UI Italic's 5,739
    // pairs (34,448 bytes) move nothing, nor do Light Italic's or Bold Italic's, still more, while Segoe UI
    // Semibold Italic, the same in every other way, is kerned by its 5,209 (31,268 bytes).
    const int longestKernSubtable = short.MaxValue;

    // The scripts a font may kern by lookups of their own, by where their letters are.
    static readonly (int First, int Last, string Tag)[] scripts =
    [
        (0x0370, 0x03FF, "grek"),
        (0x0400, 0x052F, "cyrl"),
        (0x0530, 0x058F, "armn"),
        (0x0590, 0x05FF, "hebr"),
        (0x0600, 0x06FF, "arab"),
        (0x0E00, 0x0E7F, "thai"),
        (0x10A0, 0x10FF, "geor"),
        (0x1400, 0x167F, "cans"),
        (0x1F00, 0x1FFF, "grek"),
        (0x3040, 0x30FF, "kana"),
        (0x4E00, 0x9FFF, "hani"),
        (0xAC00, 0xD7A3, "hang")
    ];

    // Each lookup is its subtables in order.
    readonly Subtable[][] latin;

    // The lookups of a glyph that is a letter of another script, where they are not the Latin ones.
    readonly Dictionary<ushort, Subtable[][]> others;

    // The kern table's pairs, where these are the font's pairs without them.
    readonly Subtable[][]? leftOut;

    PairKerning(Subtable[][] latin, Dictionary<ushort, Subtable[][]> others, Subtable[][]? leftOut = null)
    {
        this.latin = latin;
        this.others = others;
        this.leftOut = leftOut;
        OpenTypeOnly = this;
    }

    /// <summary>
    /// The pairs of <c>GPOS</c> alone, which are all that Word gives a run that asks for a typographic
    /// feature (<see cref="RunProperties.HasTypographicFeatures"/>).
    /// </summary>
    public PairKerning OpenTypeOnly { get; private init; }

    /// <summary>
    /// Whether Latin text is kerned by the font's <c>GPOS</c>, which Word then sets by the font's OpenType
    /// tables altogether, rather than by its <c>kern</c> table.
    /// </summary>
    public bool IsOpenType { get; private init; }

    /// <summary>
    /// What the pair adjusts the advance of <paramref name="first"/> by, in design units: 0 when it does
    /// not kern.
    /// </summary>
    public int KernUnits(ushort first, ushort second)
    {
        var lookups = latin;
        if (others.Count > 0 &&
            (others.TryGetValue(first, out var own) ||
             others.TryGetValue(second, out own)))
        {
            lookups = own;
        }

        if (ReferenceEquals(lookups, leftOut))
        {
            return 0;
        }

        var units = 0;
        foreach (var lookup in lookups)
        {
            foreach (var subtable in lookup)
            {
                if (subtable.TryGet(first, second, out var adjustment))
                {
                    units += adjustment;
                    break;
                }
            }
        }

        return units;
    }

    /// <summary>
    /// Reads the kerning out of a font's raw <c>GPOS</c> and <c>kern</c> tables, either of which may be
    /// empty. Null when they hold no pair of use.
    /// </summary>
    public static PairKerning? Read(ReadOnlySpan<byte> gpos, ReadOnlySpan<byte> kern, IReadOnlyDictionary<int, ushort> glyphs)
    {
        var table = ReadKern(kern);
        var subtables = new Dictionary<ushort, Subtable[]>();
        var latinLookups = KernLookups(gpos, "latn");
        var latin = Lookups(gpos, latinLookups, table, subtables);

        // Letters the scripts share are drawn by one glyph in many fonts, which is then the Latin one's.
        var letters = new HashSet<ushort>();
        var others = new Dictionary<ushort, Subtable[][]>();
        foreach (var script in scripts.GroupBy(_ => _.Tag))
        {
            var lookups = KernLookups(gpos, script.Key);
            if (lookups == null ? latinLookups == null : latinLookups != null && lookups.SequenceEqual(latinLookups))
            {
                continue;
            }

            if (letters.Count == 0)
            {
                letters = [.. glyphs.Where(_ => _.Key < scripts[0].First).Select(_ => _.Value)];
            }

            var own = Lookups(gpos, lookups, table, subtables);
            foreach (var (first, last, _) in script)
            {
                for (var codepoint = first; codepoint <= last; codepoint++)
                {
                    if (glyphs.TryGetValue(codepoint, out var glyph) &&
                        !letters.Contains(glyph))
                    {
                        others.TryAdd(glyph, own);
                    }
                }
            }
        }

        if (latin.Length == 0 &&
            others.Values.All(_ => _.Length == 0))
        {
            return null;
        }

        var isOpenType = latinLookups != null;
        if (table.Length == 0)
        {
            return new(latin, others)
            {
                IsOpenType = isOpenType
            };
        }

        return new(latin, others)
        {
            IsOpenType = isOpenType,
            OpenTypeOnly = new(latin, others, leftOut: table)
            {
                IsOpenType = isOpenType
            }
        };
    }

    static Subtable[][] Lookups(ReadOnlySpan<byte> gpos, SortedSet<ushort>? lookups, Subtable[][] table, Dictionary<ushort, Subtable[]> read)
    {
        if (lookups == null)
        {
            return table;
        }

        var found = new List<Subtable[]>();
        foreach (var index in lookups)
        {
            if (!read.TryGetValue(index, out var subtables))
            {
                read[index] = subtables = ReadLookup(gpos, index);
            }

            if (subtables.Length > 0)
            {
                found.Add(subtables);
            }
        }

        return [.. found];
    }

    // The lookups of the script's kern feature, or null where it has none. A script the font does not
    // name is written with its default one, and without that as Latin.
    static SortedSet<ushort>? KernLookups(ReadOnlySpan<byte> gpos, string script)
    {
        if (gpos.Length < 10)
        {
            return null;
        }

        var scriptList = ReadU16(gpos, 4);
        var featureList = ReadU16(gpos, 6);
        if (scriptList == 0 ||
            featureList == 0 ||
            ReadU16(gpos, 8) == 0)
        {
            return null;
        }

        var table = Script(gpos, scriptList, script) ??
                    Script(gpos, scriptList, "DFLT") ??
                    Script(gpos, scriptList, "latn");
        if (table is not { } offset ||
            ReadU16(gpos, offset) is not (> 0 and var language))
        {
            return null;
        }

        SortedSet<ushort>? lookups = null;
        var system = offset + language;
        var used = ReadU16(gpos, system + 4);
        for (var i = 0; i < used; i++)
        {
            var record = featureList + 2 + 6 * ReadU16(gpos, system + 6 + 2 * i);
            if (!gpos.Slice(record, 4).SequenceEqual("kern"u8))
            {
                continue;
            }

            lookups ??= [];
            var feature = featureList + ReadU16(gpos, record + 4);
            var count = ReadU16(gpos, feature + 2);
            for (var j = 0; j < count; j++)
            {
                lookups.Add(ReadU16(gpos, feature + 4 + 2 * j));
            }
        }

        return lookups;
    }

    static int? Script(ReadOnlySpan<byte> gpos, int scriptList, string tag)
    {
        var count = ReadU16(gpos, scriptList);
        for (var i = 0; i < count; i++)
        {
            var record = scriptList + 2 + 6 * i;
            if (Encoding.ASCII.GetString(gpos.Slice(record, 4)) == tag)
            {
                return scriptList + ReadU16(gpos, record + 4);
            }
        }

        return null;
    }

    static Subtable[] ReadLookup(ReadOnlySpan<byte> gpos, ushort index)
    {
        var lookupList = ReadU16(gpos, 8);
        if (index >= ReadU16(gpos, lookupList))
        {
            return [];
        }

        var lookup = lookupList + ReadU16(gpos, lookupList + 2 + 2 * index);
        var lookupType = ReadU16(gpos, lookup);
        var count = ReadU16(gpos, lookup + 4);
        var subtables = new List<Subtable>();
        for (var i = 0; i < count; i++)
        {
            var offset = lookup + ReadU16(gpos, lookup + 6 + 2 * i);
            var type = lookupType;
            if (type == 9)
            {
                // extension positioning: real type + 32-bit offset from the extension header
                type = ReadU16(gpos, offset + 2);
                offset += (int) ReadU32(gpos, offset + 4);
            }

            if (type == 2 &&
                ReadPairPos(gpos, offset) is { } subtable)
            {
                subtables.Add(subtable);
            }
        }

        return [.. subtables];
    }

    // The kern table's horizontal pairs (format 0, the one Windows reads), each subtable added to the last.
    static Subtable[][] ReadKern(ReadOnlySpan<byte> kern)
    {
        if (kern.Length < 4 ||
            ReadU16(kern, 0) != 0)
        {
            return [];
        }

        var subtables = new List<Subtable[]>();
        var count = ReadU16(kern, 2);
        var offset = 4;
        for (var i = 0; i < count && offset + 14 <= kern.Length; i++)
        {
            var length = ReadU16(kern, offset + 2);
            var coverage = ReadU16(kern, offset + 4);
            var pairCount = ReadU16(kern, offset + 6);

            // Horizontal, and neither minimum values nor across the line.
            if (coverage >> 8 == 0 &&
                (coverage & 7) == 1 &&
                pairCount > 0 &&
                14 + 6 * pairCount <= longestKernSubtable)
            {
                var pairs = new Dictionary<uint, short>(pairCount);
                for (var j = 0; j < pairCount; j++)
                {
                    var pair = offset + 14 + 6 * j;
                    pairs.TryAdd(ReadU32(kern, pair), (short) ReadU16(kern, pair + 4));
                }

                subtables.Add([new PairSubtable(pairs)]);
            }

            if (length < 14)
            {
                break;
            }

            offset += length;
        }

        return [.. subtables];
    }

    static Subtable? ReadPairPos(ReadOnlySpan<byte> gpos, int subtable)
    {
        var format = ReadU16(gpos, subtable);
        var valueFormat1 = ReadU16(gpos, subtable + 4);
        var valueFormat2 = ReadU16(gpos, subtable + 6);
        var valuesLength = 2 * (BitOperations.PopCount(valueFormat1) + BitOperations.PopCount(valueFormat2));
        var coverage = ReadCoverage(gpos, subtable + ReadU16(gpos, subtable + 2));

        if (format == 1)
        {
            var pairs = new Dictionary<uint, short>();
            var pairSetCount = ReadU16(gpos, subtable + 8);
            for (var i = 0; i < pairSetCount && i < coverage.Count; i++)
            {
                var pairSet = subtable + ReadU16(gpos, subtable + 10 + 2 * i);
                var pairCount = ReadU16(gpos, pairSet);
                var record = pairSet + 2;
                for (var j = 0; j < pairCount; j++)
                {
                    pairs.TryAdd(Pair(coverage[i], ReadU16(gpos, record)), ReadXAdvance(gpos, record + 2, valueFormat1));
                    record += 2 + valuesLength;
                }
            }

            return new PairSubtable(pairs);
        }

        if (format != 2)
        {
            return null;
        }

        var firstClasses = ReadClassDef(gpos, subtable + ReadU16(gpos, subtable + 8));
        var secondClasses = ReadClassDef(gpos, subtable + ReadU16(gpos, subtable + 10));
        var firstCount = ReadU16(gpos, subtable + 12);
        var secondCount = ReadU16(gpos, subtable + 14);
        if ((long) firstCount * secondCount * Math.Max(valuesLength, 1) > gpos.Length)
        {
            return null;
        }

        var matrix = new short[firstCount * secondCount];
        for (var i = 0; i < matrix.Length; i++)
        {
            matrix[i] = ReadXAdvance(gpos, subtable + 16 + i * valuesLength, valueFormat1);
        }

        return new ClassSubtable([.. coverage], firstClasses, secondClasses, secondCount, matrix);
    }

    static uint Pair(ushort first, ushort second) =>
        (uint) first << 16 | second;

    abstract class Subtable
    {
        // False where the subtable says nothing of the pair, and the next one is asked.
        public abstract bool TryGet(ushort first, ushort second, out short adjustment);
    }

    // Exact pairs, by Pair.
    sealed class PairSubtable(Dictionary<uint, short> pairs) :
        Subtable
    {
        public override bool TryGet(ushort first, ushort second, out short adjustment) =>
            pairs.TryGetValue(Pair(first, second), out adjustment);
    }

    // Every pair whose first glyph it covers, by the classes the two are in.
    sealed class ClassSubtable(
        HashSet<ushort> coverage,
        Dictionary<ushort, ushort> firstClasses,
        Dictionary<ushort, ushort> secondClasses,
        int secondClassCount,
        short[] matrix) :
        Subtable
    {
        public override bool TryGet(ushort first, ushort second, out short adjustment)
        {
            adjustment = 0;
            if (!coverage.Contains(first))
            {
                return false;
            }

            int secondClass = secondClasses.GetValueOrDefault(second);
            var index = firstClasses.GetValueOrDefault(first) * secondClassCount + secondClass;
            if (secondClass >= secondClassCount ||
                index >= matrix.Length)
            {
                return false;
            }

            adjustment = matrix[index];
            return true;
        }
    }

    static List<ushort> ReadCoverage(ReadOnlySpan<byte> gpos, int offset)
    {
        var glyphs = new List<ushort>();
        var format = ReadU16(gpos, offset);
        if (format == 1)
        {
            var count = ReadU16(gpos, offset + 2);
            for (var i = 0; i < count; i++)
            {
                glyphs.Add(ReadU16(gpos, offset + 4 + 2 * i));
            }
        }
        else if (format == 2)
        {
            var rangeCount = ReadU16(gpos, offset + 2);
            for (var i = 0; i < rangeCount; i++)
            {
                var start = ReadU16(gpos, offset + 4 + 6 * i);
                var end = ReadU16(gpos, offset + 6 + 6 * i);
                for (var g = start;
                     g <= end &&
                     g >= start;
                     g++)
                {
                    glyphs.Add(g);
                }
            }
        }

        return glyphs;
    }

    static Dictionary<ushort, ushort> ReadClassDef(ReadOnlySpan<byte> gpos, int offset)
    {
        var classes = new Dictionary<ushort, ushort>();
        var format = ReadU16(gpos, offset);
        if (format == 1)
        {
            var start = ReadU16(gpos, offset + 2);
            var count = ReadU16(gpos, offset + 4);
            for (var i = 0; i < count; i++)
            {
                var cls = ReadU16(gpos, offset + 6 + 2 * i);
                if (cls != 0)
                {
                    classes[(ushort) (start + i)] = cls;
                }
            }
        }
        else if (format == 2)
        {
            var rangeCount = ReadU16(gpos, offset + 2);
            for (var i = 0; i < rangeCount; i++)
            {
                var start = ReadU16(gpos, offset + 4 + 6 * i);
                var end = ReadU16(gpos, offset + 6 + 6 * i);
                var cls = ReadU16(gpos, offset + 8 + 6 * i);
                if (cls == 0)
                {
                    continue;
                }

                for (var g = start; g <= end && g >= start; g++)
                {
                    classes[g] = cls;
                }
            }
        }

        return classes;
    }

    // xAdvance sits after any xPlacement/yPlacement the value format declares
    static short ReadXAdvance(ReadOnlySpan<byte> gpos, int offset, ushort valueFormat)
    {
        if ((valueFormat & 0x0004) == 0)
        {
            return 0;
        }

        var pos = offset;
        if ((valueFormat & 0x0001) != 0)
        {
            pos += 2;
        }

        if ((valueFormat & 0x0002) != 0)
        {
            pos += 2;
        }

        return (short) ReadU16(gpos, pos);
    }

    static ushort ReadU16(ReadOnlySpan<byte> data, int offset) =>
        (ushort) ((data[offset] << 8) | data[offset + 1]);

    static uint ReadU32(ReadOnlySpan<byte> data, int offset) =>
        ((uint) data[offset] << 24) | ((uint) data[offset + 1] << 16) | ((uint) data[offset + 2] << 8) | data[offset + 3];
}
