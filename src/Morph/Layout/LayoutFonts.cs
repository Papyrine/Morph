/// <summary>
/// Builds the layout engine's font-metrics resolver and paragraph measurer from a conversion's font
/// settings — the production analogue of the tests' <c>LayoutTestFonts</c>. The measurer reads OpenType
/// metrics (<see cref="FontMetrics"/>) so the <see cref="Fragmenter"/> wraps and paginates without a
/// backend font library; the same <c>FontDirectory</c> then feeds the painter's PdfSharp resolver, so the
/// measure pass and the paint pass pick the same face. Directory + bundled seed + the user
/// <c>FontFallback</c> alias + DefaultFont last resort mirror the shared <see cref="FontResolver{TFont}"/>
/// the raster backends use. An OS-level system fallback for a metrics face is not wired yet — a directory
/// or bundled miss falls through to DefaultFont.
/// </summary>
static class LayoutFonts
{
    // The bundled faces' metrics, read once for the process: a face's metrics are what its bytes say and
    // nothing changes them, and reading one expands its whole character map, its kerning and its
    // ligatures, which every layout paid for five faces over before it measured a word.
    static readonly Lazy<((string Name, int Weight, bool Italic) Key, FontMetrics Font)[]> bundled = new(() => [.. FontResolver<FontMetrics>.BuildBundledSeed(bytes => FontMetricsReader.Read(new MemoryStream(bytes))!)]);

    // The bundled faces' glyph outlines, read once for the process like their metrics: an outline set is
    // what the face's bytes say, held in arrays nothing writes to after reading.
    static readonly Lazy<((string Name, int Weight, bool Italic) Key, GlyphOutlines Font)[]> bundledOutlines = new(() =>
    [
        .. FontResolver<GlyphOutlines>.BuildBundledSeed(bytes => GlyphOutlines.Read(new MemoryStream(bytes))!)
            .Where(_ => _.Font != null)
    ]);

    // The faces read from disk, kept for the process as the bundled ones are: each export and layout
    // builds a resolver of its own, and a document in a face the directory holds read that face's whole
    // character map, kerning and ligatures again every time. Keyed by the file's write time and length
    // too, so a font replaced on disk is read afresh.
    static readonly ConcurrentDictionary<(string Path, int Index, DateTime Written, long Length), FontMetrics?> loaded = new();

    static FontMetrics? Load(string path, int index)
    {
        var file = new FileInfo(path);
        if (!file.Exists)
        {
            return FontMetricsReader.Read(path, index);
        }

        return loaded.GetOrAdd((file.FullName, index, file.LastWriteTimeUtc, file.Length), key => FontMetricsReader.Read(key.Path, key.Index));
    }

    public static FontResolver<FontMetrics> CreateResolver(string? fontDirectory, Func<string, string?>? fontFallback) =>
        new(
            loadFace: (face, _) => Load(face.Path, face.Index),
            systemFallback: null,
            releaseFont: null,
            fontDirectory: fontDirectory,
            fontFallback: fontFallback,
            seed: bundled.Value);

    /// <summary>
    /// The measurer a conversion lays its text out with, over the fonts of <paramref name="resolver"/>: a
    /// character its run's font lacks is borrowed from another of them (<see cref="GlyphBorrower"/>).
    /// </summary>
    public static CanonicalParagraphMeasurer Measurer(FontResolver<FontMetrics> resolver, double fontWidthScale = 1.0, CompatibilitySettings? compatibility = null)
    {
        var resolveFont = ToDelegate(resolver);
        return new(
            resolveFont,
            fontWidthScale,
            compatibility,
            resolver.Covers,
            new(resolveFont, resolver.Covers, resolver.FamiliesWith),
            resolver.CanResolve);
    }

    /// <summary>
    /// The faces' glyph outlines, resolved as <see cref="CreateResolver"/> resolves their metrics, for
    /// an export that draws text as shapes. A face with no TrueType outlines does not load.
    /// </summary>
    public static FontResolver<GlyphOutlines> CreateOutlineResolver(string? fontDirectory, Func<string, string?>? fontFallback) =>
        new(
            loadFace: (face, _) => GlyphOutlines.Read(face.Path, face.Index),
            systemFallback: null,
            releaseFont: null,
            fontDirectory: fontDirectory,
            fontFallback: fontFallback,
            seed: bundledOutlines.Value);

    /// <summary>
    /// Adapts <see cref="FontResolver{TFont}.Resolve"/> to the measurer's contract. A family the resolver
    /// cannot serve (no bundled face, no FontFallbacks alias) retries as
    /// <see cref="DefaultFontSettings.DefaultFont"/> — the same last resort
    /// <c>PdfFontResolver.ResolveTypeface</c> and the raster backends apply, so the measurer sizes the
    /// line the painter will draw. Without it an unresolvable mark font measured a ZERO-height line:
    /// brochures/03's first paragraph (mark font Biome, unbundled) collapsed and started the full-page
    /// table 16pt high. The measurer reads a null metric as an unresolved font (zero width), so only the
    /// terminal case — even DefaultFont fails — is translated into null.
    /// </summary>
    public static Func<string, bool, bool, FontMetrics?> ToDelegate(FontResolver<FontMetrics> resolver) =>
        (family, bold, italic) =>
        {
            try
            {
                return resolver.Resolve(family, bold, italic);
            }
            catch (InvalidOperationException)
            {
            }

            try
            {
                return resolver.Resolve(DefaultFontSettings.DefaultFont, bold, italic);
            }
            catch (InvalidOperationException)
            {
                return null;
            }
        };
}
