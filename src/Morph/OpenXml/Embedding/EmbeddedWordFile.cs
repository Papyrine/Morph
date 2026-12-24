namespace Morph;

/// <summary>
/// Opens a Word file embedded in a document (<c>w:altChunk</c>), held in memory, or one of a kind that is made a
/// Word file of.
/// </summary>
static class EmbeddedWordFile
{
    /// <summary>
    /// The file's package, or null when what is embedded is no file of the kind its type says, or is larger than
    /// <paramref name="budget"/> has room for.
    /// </summary>
    public static WordprocessingDocument? Open(byte[] file, MimeHeader contentType, EmbeddedBudget budget)
    {
        var package = EmbeddedKinds.Of(contentType) switch
        {
            EmbeddedKind.Rtf => budget.Take(file.Length) && RtfImport.ToWord(file) is { } made ? new(made) : null,
            EmbeddedKind.Text => budget.Take(file.Length) && !file.IsZip()
                ? new(PlainText.ToWord(EmbeddedCharset.ReadText(file, contentType.Parameters.GetValueOrDefault("charset"))))
                : null,
            _ => file.IsZip() ? new(file) : FlatPackage.Read(file, budget.Left)
        };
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
