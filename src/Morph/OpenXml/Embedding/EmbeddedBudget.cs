namespace Morph;

/// <summary>
/// How much one document's embedded files may come to, those embedded in them included. A file of a few
/// kilobytes can embed itself, or ten files that each embed ten, and each is read where it stands, so what
/// is on the disk says nothing of what there is to read.
/// </summary>
sealed class EmbeddedBudget
{
    /// <summary>
    /// How deep files embed files. Word read twelve of them in one another (2026-12-24), the most it was
    /// given.
    /// </summary>
    public const int MaxDepth = 16;

    /// <summary>
    /// How deep the elements that hold the files may stand, one file's within another's. Each file's own go
    /// to <see cref="XmlNesting.Limit"/>, and the parser goes down them all on the one stack.
    /// </summary>
    public const int MaxMarkupDepth = 128;

    // What opening a file costs beside its bytes, which bounds how many are opened
    const int perFile = 32 << 10;

    /// <summary>The bytes left to read.</summary>
    public long Left { get; private set; } = 256 << 20;

    /// <summary>Takes a file's bytes, unpacked, off what is left; false when there is no room for it.</summary>
    public bool Take(long bytes)
    {
        if (bytes < 0 ||
            bytes > Left - perFile)
        {
            return false;
        }

        Left -= bytes + perFile;
        return true;
    }
}
