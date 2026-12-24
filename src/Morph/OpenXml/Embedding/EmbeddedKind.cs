namespace Morph;

/// <summary>What reads a file a document embeds (<c>w:altChunk</c>).</summary>
enum EmbeddedKind
{
    /// <summary>A kind nothing reads, which is left out of the document.</summary>
    None,

    /// <summary>HTML, XHTML and plain text (<see cref="HtmlParser"/>).</summary>
    Html,

    /// <summary>
    /// A Word file (<see cref="EmbeddedWordFile"/>), zipped or in one XML file (<see cref="FlatPackage"/>).
    /// </summary>
    Word
}
