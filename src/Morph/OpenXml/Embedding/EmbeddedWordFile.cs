namespace Morph;

/// <summary>Opens a Word file embedded in a document (<c>w:altChunk</c>), held in memory.</summary>
static class EmbeddedWordFile
{
    /// <summary>
    /// The file's package, or null when what is embedded is no Word file, or is larger than
    /// <paramref name="budget"/> has room for.
    /// </summary>
    public static WordprocessingDocument? Open(byte[] file, EmbeddedBudget budget)
    {
        var package = file.IsZip() ? new(file) : FlatPackage.Read(file, budget.Left);
        if (package == null ||
            !budget.Take(UnpackedLength(package)))
        {
            return null;
        }

        package.Position = 0;
        return WordPackage.Open(StrictToTransitional.Normalize(package), streamed: true);
    }

    static long UnpackedLength(MemoryStream package)
    {
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Sum(_ => _.Length);
    }

    static bool IsZip(this byte[] file) =>
        file is [(byte) 'P', (byte) 'K', 3, 4, ..];
}
