/// <summary>
/// Shared font resolution for the layout-engine tests: indexes the bundled <c>src/Fonts</c> directory
/// and resolves a family + style to <see cref="FontMetrics"/> the same way the renderers pick a face,
/// plus a ready <see cref="CanonicalParagraphMeasurer"/> over it.
/// </summary>
static class LayoutTestFonts
{
    static readonly string directory = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    static readonly FontFileCache cache = new(
        FontCacheLoader.EnumerateFontFilesInDirectory(directory, recursive: true),
        OpenTypeReader.ReadFaces);

    // Each face's metrics, read once for the run: a measurer of a test's own asks for a face over and
    // over, and reading one expands its whole character map and its kerning every time.
    static readonly ConcurrentDictionary<(string Path, int Index), FontMetrics?> metrics = new();

    public static FontMetrics? Resolve(string family, bool bold, bool italic)
    {
        var candidates = FontHelpers.GetCandidateNames(family);
        if (!cache.TryGet(candidates, out var faces) || faces.Length == 0)
        {
            return null;
        }

        var weight = FontHelpers.ResolveTargetWeight(family, bold);
        var best = faces.OrderBy(_ => FontHelpers.ScoreFace(_, weight, italic)).First();
        return metrics.GetOrAdd((best.Path, best.Index), _ => FontMetricsReader.Read(_.Path, _.Index));
    }

    public static readonly CanonicalParagraphMeasurer Measurer = new(Resolve);
}
