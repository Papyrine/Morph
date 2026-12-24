namespace Morph;

/// <summary>
/// Numbers for what the files embedded in one document bring into it, so that no two are the same thing.
/// </summary>
sealed class EmbeddedNumbers
{
    int lists;
    int files;

    /// <summary>An id for a list. A document's own are positive, and 0 is no list.</summary>
    public int NextList() => --lists;

    public int NextFile() => ++files;
}
