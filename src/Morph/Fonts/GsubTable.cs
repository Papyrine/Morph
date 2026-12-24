/// <summary>
/// A font's glyph substitutions (<c>GSUB</c>), applied for the features a run asks for
/// (<see cref="GlyphFeatures"/>): the lookups the features of the Latin script's default language name, else
/// the default script's, in the order the font lists its lookups, each over the whole text. Read off the
/// table's bytes as they are asked for. Single, multiple, alternate (its first), ligature and extension
/// substitutions are done, and contextual and chained ones by coverage (format 3), the only format the
/// features Word offers are written in in the bundled fonts and in those Windows and Office bring. A
/// lookup's flags are not read, so no ligature is made across a combining mark.
/// </summary>
sealed class GsubTable(byte[] data)
{
    // How deep a contextual lookup may ask for another, which a font can make go round.
    const int maxDepth = 6;

    // How many subtables, and glyphs of a context, one text may try for each of its glyphs. Segoe Script's
    // contextual alternates, the most of any font here, are about a thousand.
    const int maxTriesPerGlyph = 20_000;

    // How many lookups the features asked for may list. A font has a few hundred.
    const int maxListed = 100_000;

    // The most glyphs worked on at once, since each ligature moves those after it up. A longer text is no
    // word, and is taken in stretches of this many.
    const int maxStretch = 1024;

    readonly ConcurrentDictionary<GlyphFeatures, ushort[]> lookups = [];

    // A table that points outside itself, or that asks for more than it could need, is not read again: the
    // font keeps its plain glyphs.
    volatile bool broken;

    /// <summary>
    /// The glyphs with the features' substitutions made, or null where they make none of these.
    /// </summary>
    public IReadOnlyList<GlyphCluster>? Substitute(IReadOnlyList<GlyphCluster> glyphs, GlyphFeatures features)
    {
        if (glyphs.Count <= maxStretch)
        {
            return SubstituteStretch(glyphs, features);
        }

        var result = new List<GlyphCluster>(glyphs.Count);
        var changed = false;
        for (var at = 0; at < glyphs.Count; at += maxStretch)
        {
            GlyphCluster[] stretch = [.. glyphs.Skip(at).Take(maxStretch)];
            var substituted = SubstituteStretch(stretch, features);
            changed |= substituted != null;
            result.AddRange(substituted ?? stretch);
        }

        return changed ? result : null;
    }

    IReadOnlyList<GlyphCluster>? SubstituteStretch(IReadOnlyList<GlyphCluster> glyphs, GlyphFeatures features)
    {
        if (broken ||
            glyphs.Count == 0)
        {
            return null;
        }

        try
        {
            var asked = lookups.GetOrAdd(features, LookupsOf);
            if (asked.Length == 0)
            {
                return null;
            }

            var text = new Text([.. glyphs], maxTriesPerGlyph * (long) glyphs.Count, 4 * glyphs.Count + 64);
            foreach (var lookup in asked)
            {
                var at = 0;
                while (at < text.Glyphs.Count &&
                       text.Tries >= 0)
                {
                    at += Math.Max(1, Apply(lookup, text, at, 0));
                }
            }

            if (text.Tries >= 0)
            {
                return text.Changed ? text.Glyphs : null;
            }
        }
        catch (Exception exception) when (exception is IndexOutOfRangeException or ArgumentOutOfRangeException)
        {
            // Points outside itself
        }

        broken = true;
        return null;
    }

    // The text being worked on, how many more subtables it may try and how many glyphs it may come to.
    sealed class Text(List<GlyphCluster> glyphs, long tries, int limit)
    {
        public List<GlyphCluster> Glyphs { get; } = glyphs;
        public long Tries { get; set; } = tries;
        public int Limit { get; } = limit;
        public bool Changed { get; private set; }

        public void Replace(int at, int count, ReadOnlySpan<ushort> with)
        {
            var start = Glyphs[at].Start;
            var end = Glyphs[at + count - 1].End;
            Glyphs.RemoveRange(at, count);
            for (var i = 0; i < with.Length; i++)
            {
                Glyphs.Insert(at + i, new(with[i], start, i == 0 ? end - start : 0));
            }

            Changed = true;
        }
    }

    ushort[] LookupsOf(GlyphFeatures features)
    {
        if (data.Length < 10)
        {
            return [];
        }

        var scriptList = U16(4);
        var featureList = U16(6);
        if (scriptList == 0 ||
            featureList == 0 ||
            U16(8) == 0 ||
            (Script(scriptList, "latn") ?? Script(scriptList, "DFLT")) is not { } script ||
            U16(script) is not (> 0 and var language))
        {
            return [];
        }

        var tags = features.Tags.ToHashSet();
        var found = new SortedSet<ushort>();
        var system = script + language;
        var listed = 0;
        var used = U16(system + 4);
        for (var i = 0; i < used; i++)
        {
            var record = featureList + 2 + 6 * U16(system + 6 + 2 * i);
            if (!tags.Contains(Tag(record)))
            {
                continue;
            }

            var feature = featureList + U16(record + 4);
            var count = U16(feature + 2);
            listed += count;
            ArgumentOutOfRangeException.ThrowIfGreaterThan(listed, maxListed);
            for (var j = 0; j < count; j++)
            {
                found.Add(U16(feature + 4 + 2 * j));
            }
        }

        return [.. found];
    }

    int? Script(int scriptList, string tag)
    {
        var count = U16(scriptList);
        for (var i = 0; i < count; i++)
        {
            var record = scriptList + 2 + 6 * i;
            if (Tag(record) == tag)
            {
                return scriptList + U16(record + 4);
            }
        }

        return null;
    }

    // Applies a lookup at one glyph: the first of its subtables that matches there. Returns how many glyphs
    // of the text it has then dealt with, 0 where none matches.
    int Apply(ushort index, Text text, int at, int depth)
    {
        var list = U16(8);
        if (--text.Tries < 0 ||
            index >= U16(list))
        {
            return 0;
        }

        var lookup = list + U16(list + 2 + 2 * index);
        var type = U16(lookup);
        var subtables = U16(lookup + 4);
        for (var i = 0; i < subtables; i++)
        {
            if (--text.Tries < 0)
            {
                return 0;
            }

            var subtable = lookup + U16(lookup + 6 + 2 * i);
            var kind = type;
            if (kind == 7)
            {
                // The real type, and where it is
                kind = U16(subtable + 2);
                subtable += (int) Math.Min(U32(subtable + 4), int.MaxValue / 2);
            }

            var done = kind switch
            {
                1 => Single(subtable, text, at),
                2 => Multiple(subtable, text, at),
                3 => Alternate(subtable, text, at),
                4 => Ligature(subtable, text, at),
                5 => Context(subtable, text, at, depth, chained: false),
                6 => Context(subtable, text, at, depth, chained: true),
                _ => 0
            };
            if (done > 0)
            {
                return done;
            }
        }

        return 0;
    }

    int Single(int subtable, Text text, int at)
    {
        var glyph = text.Glyphs[at].Glyph;
        if (Covered(subtable + U16(subtable + 2), glyph) is not { } index)
        {
            return 0;
        }

        ushort with;
        if (U16(subtable) == 1)
        {
            with = (ushort) (glyph + U16(subtable + 4));
        }
        else
        {
            if (index >= U16(subtable + 4))
            {
                return 0;
            }

            with = U16(subtable + 6 + 2 * index);
        }

        if (with != glyph)
        {
            text.Replace(at, 1, [with]);
        }

        return 1;
    }

    int Multiple(int subtable, Text text, int at)
    {
        if (SetOf(subtable, text, at) is not { } sequence ||
            U16(sequence) is not (> 0 and var count) ||
            text.Glyphs.Count + count > text.Limit)
        {
            return 0;
        }

        var with = new ushort[count];
        for (var i = 0; i < count; i++)
        {
            with[i] = U16(sequence + 2 + 2 * i);
        }

        text.Replace(at, 1, with);
        return count;
    }

    int Alternate(int subtable, Text text, int at)
    {
        if (SetOf(subtable, text, at) is not { } alternates ||
            U16(alternates) == 0)
        {
            return 0;
        }

        text.Replace(at, 1, [U16(alternates + 2)]);
        return 1;
    }

    // The first ligature of the font's own order whose glyphs follow, its order being its preference.
    int Ligature(int subtable, Text text, int at)
    {
        if (SetOf(subtable, text, at) is not { } set)
        {
            return 0;
        }

        var glyphs = text.Glyphs;
        var ligatures = U16(set);
        text.Tries -= ligatures;
        for (var i = 0; i < ligatures; i++)
        {
            var ligature = set + U16(set + 2 + 2 * i);
            var components = U16(ligature + 2);
            if (components < 2 ||
                at + components > glyphs.Count)
            {
                continue;
            }

            var matched = 1;
            while (matched < components &&
                   glyphs[at + matched].Glyph == U16(ligature + 2 + 2 * matched))
            {
                matched++;
            }

            if (matched == components)
            {
                text.Replace(at, components, [U16(ligature)]);
                return 1;
            }
        }

        return 0;
    }

    // What a subtable of format 1 holds for the glyph: an offset for each glyph of its coverage.
    int? SetOf(int subtable, Text text, int at)
    {
        if (U16(subtable) != 1 ||
            Covered(subtable + U16(subtable + 2), text.Glyphs[at].Glyph) is not { } index ||
            index >= U16(subtable + 4))
        {
            return null;
        }

        return subtable + U16(subtable + 6 + 2 * index);
    }

    // A substitution made only among certain glyphs: each of the text's is looked for in a coverage of its
    // own, and then other lookups are applied to some of them. One that names no lookup matches and leaves
    // the glyphs alone, which is how a font says where a later subtable does not apply.
    int Context(int subtable, Text text, int at, int depth, bool chained)
    {
        if (U16(subtable) != 3)
        {
            return 0;
        }

        var glyphs = text.Glyphs;
        var next = subtable + 2;
        if (chained)
        {
            // The nearest glyph first
            var before = U16(next);
            for (var i = 0; i < before; i++)
            {
                if (!Matches(at - 1 - i, i))
                {
                    return 0;
                }
            }

            next += 2 + 2 * before;
        }

        var count = U16(next);
        // An unchained one says how many lookups it has before its coverages, and a chained one after.
        var records = chained ? 0 : U16(next + 2);
        next += chained ? 0 : 2;
        for (var i = 0; i < count; i++)
        {
            if (!Matches(at + i, i))
            {
                return 0;
            }
        }

        next += 2 + 2 * count;
        if (chained)
        {
            var after = U16(next);
            for (var i = 0; i < after; i++)
            {
                if (!Matches(at + count + i, i))
                {
                    return 0;
                }
            }

            next += 2 + 2 * after;
            records = U16(next);
            next += 2;
        }

        if (count == 0)
        {
            return 0;
        }

        var length = (int) count;
        text.Tries -= records;
        for (var i = 0; i < records && depth < maxDepth; i++)
        {
            var position = U16(next + 4 * i);
            if (position >= length)
            {
                continue;
            }

            var were = glyphs.Count;
            Apply(U16(next + 4 * i + 2), text, at + position, depth + 1);
            length = Math.Max(1, length + glyphs.Count - were);
        }

        return length;

        bool Matches(int position, int coverage) =>
            position >= 0 &&
            position < glyphs.Count &&
            --text.Tries >= 0 &&
            Covered(subtable + U16(next + 2 + 2 * coverage), glyphs[position].Glyph) != null;
    }

    // Where the glyph stands in a coverage table, or null where it is not in it.
    int? Covered(int coverage, ushort glyph)
    {
        var ranges = U16(coverage) == 2;
        var width = ranges ? 6 : 2;
        var low = 0;
        var high = U16(coverage + 2) - 1;
        while (low <= high)
        {
            var middle = (low + high) / 2;
            var entry = coverage + 4 + width * middle;
            if (glyph < U16(entry))
            {
                high = middle - 1;
            }
            else if (glyph > U16(ranges ? entry + 2 : entry))
            {
                low = middle + 1;
            }
            else
            {
                return ranges ? U16(entry + 4) + glyph - U16(entry) : middle;
            }
        }

        return null;
    }

    string Tag(int offset) => Encoding.ASCII.GetString(data.AsSpan(offset, 4));

    ushort U16(int offset) => (ushort) ((data[offset] << 8) | data[offset + 1]);

    uint U32(int offset) => ((uint) U16(offset) << 16) | U16(offset + 2);
}
