/// <summary>
/// A name-indexed view of font files available from one of the system font caches
/// (cloud, Office, user, system) or from a custom font directory. The cache reads
/// each font's <c>name</c> table at construction time and indexes the file under
/// every name it declares — Family, Full Name, PostScript Name, Typographic
/// Family/Subfamily — so a request like <c>"Segoe UI Semilight"</c> matches the
/// face directly without falling back to suffix-stripping heuristics.
/// </summary>
sealed class FontFileCache
{
    Dictionary<string, FontFace[]> index;

    /// <summary>
    /// Builds an index from <paramref name="fontFiles"/> using <paramref name="readFaces"/>
    /// (typically <see cref="OpenTypeReader.ReadFaces(string)"/>) to extract per-face metadata
    /// and the names each face should be indexed under.
    /// </summary>
    public FontFileCache(
        IEnumerable<string> fontFiles,
        Func<string, IEnumerable<(FontFace Face, IReadOnlyList<string> Names)>> readFaces)
    {
        var temp = new Dictionary<string, List<FontFace>>(StringComparer.OrdinalIgnoreCase);

        foreach (var fontFile in fontFiles)
        {
            // The extractor is typically an iterator, so exceptions surface during
            // enumeration — keep the foreach inside the try.
            try
            {
                foreach (var (face, names) in readFaces(fontFile))
                {
                    foreach (var name in names)
                    {
                        if (string.IsNullOrEmpty(name))
                        {
                            continue;
                        }

                        if (!temp.TryGetValue(name, out var list))
                        {
                            list = [];
                            temp[name] = list;
                        }

                        list.Add(face);
                    }
                }
            }
            catch
            {
                // Files that fail to parse simply aren't indexed — they can't be served
                // anyway, and the next cache layer (e.g. system fallback) gets a chance.
            }
        }

        var final = new Dictionary<string, FontFace[]>(temp.Count, StringComparer.OrdinalIgnoreCase);
        foreach (var kvp in temp)
        {
            final[kvp.Key] = [.. kvp.Value];
        }

        index = final;
        families = new(ReadFamilies);
    }

    // Every family here with the characters its plainest face has, in a fixed order, read when the first
    // character is looked for: reading the maps of the hundreds a machine can have takes a tenth of a second.
    readonly Lazy<(string Family, (int First, int Last)[] Coverage)[]> families;

    (string Family, (int First, int Last)[] Coverage)[] ReadFamilies() =>
    [
        .. index.Values
            .SelectMany(_ => _)
            .Where(_ => _.Family is { } family &&
                        !family.StartsWith('.') &&
                        !placeholders.Contains(family))
            .GroupBy(_ => _.Family, StringComparer.OrdinalIgnoreCase)
            .Select(_ => _
                .OrderBy(face => FontHelpers.ScoreFace(face, 400, false))
                .ThenBy(face => face.Path, StringComparer.Ordinal)
                .First())
            .OrderBy(_ => _.Family, StringComparer.OrdinalIgnoreCase)
            .ThenBy(_ => _.Family, StringComparer.Ordinal)
            .Select(_ => (_.Family!, FontMetricsReader.ReadCoverage(_.Path, _.Index)))
    ];

    // Fonts whose glyph for a character is a box that says which one is missing.
    static readonly HashSet<string> placeholders =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "Adobe Blank",
        "Adobe NotDef",
        "LastResort",
        "Last Resort",
        "Last Resort High-Efficiency",
        "Unicode BMP Fallback SIL"
    ];

    /// <summary>
    /// The families here with a glyph for <paramref name="codepoint"/>, by name: the last place a character
    /// is looked for that the fonts Word borrows from (<see cref="GlyphLenders"/>) do not have.
    /// </summary>
    public IEnumerable<string> FamiliesWith(int codepoint)
    {
        foreach (var (family, coverage) in families.Value)
        {
            var low = 0;
            var high = coverage.Length - 1;
            while (low <= high)
            {
                var middle = (low + high) / 2;
                if (codepoint < coverage[middle].First)
                {
                    high = middle - 1;
                }
                else if (codepoint > coverage[middle].Last)
                {
                    low = middle + 1;
                }
                else
                {
                    yield return family;
                    break;
                }
            }
        }
    }

    /// <summary>
    /// Convenience constructor for tests that supply a string-based extractor (one or
    /// more family names per file) without OS/2 metrics. Synthesises a placeholder
    /// <see cref="FontFace"/> with default weight/width/italic so the legacy lookup
    /// path keeps working in unit tests.
    /// </summary>
    public FontFileCache(
        IEnumerable<string> fontFiles,
        Func<string, IEnumerable<string>> readFamilyNames) :
        this(fontFiles, file => Wrap(file, readFamilyNames))
    {
    }

    static IEnumerable<(FontFace Face, IReadOnlyList<string> Names)> Wrap(
        string file, Func<string, IEnumerable<string>> readFamilyNames)
    {
        var names = readFamilyNames(file)
            .Where(_ => !string.IsNullOrEmpty(_))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        if (names.Length == 0)
        {
            yield break;
        }

        yield return (
            new()
            {
                Path = file,
                Index = 0,
                Weight = 400,
                Width = 5,
                Italic = false
            },
            names);
    }

    /// <summary>
    /// Looks up faces by exact name, falling back to a weight-stripped base name
    /// (e.g. <c>"Arial Bold"</c> → <c>"Arial"</c>) only when the exact name isn't
    /// indexed. The fallback exists so synthetic test caches and badly-named files
    /// still resolve; well-formed font files declare their full name in the
    /// <c>name</c> table and hit the exact-match path.
    /// </summary>
    public bool TryGet(string candidateName, [NotNullWhen(true)] out FontFace[]? faces)
    {
        if (index.TryGetValue(candidateName, out faces))
        {
            return true;
        }

        var baseName = FontHelpers.StripWeightSuffixes(candidateName);
        if (baseName != candidateName &&
            index.TryGetValue(baseName, out faces))
        {
            return true;
        }

        faces = null;
        return false;
    }

    /// <summary>
    /// Looks up faces by iterating the priority-ordered name candidates
    /// (as named, then stripped). Returns the first match.
    /// </summary>
    public bool TryGet(FontNameCandidates candidates, [NotNullWhen(true)] out FontFace[]? faces)
    {
        foreach (var name in EnumerateCandidateNames(candidates))
        {
            if (TryGet(name, out faces))
            {
                return true;
            }
        }

        faces = null;
        return false;
    }

    public bool Contains(string candidateName) => TryGet(candidateName, out _);

    /// <summary>
    /// Enumerates candidate names in priority order, skipping duplicates.
    /// </summary>
    public static IEnumerable<string> EnumerateCandidateNames(FontNameCandidates candidates)
    {
        yield return candidates.Original;

        if (candidates.Stripped != null)
        {
            yield return candidates.Stripped;
        }
    }
}
