namespace Morph;

/// <summary>What reads a file a document embeds (<c>w:altChunk</c>).</summary>
enum EmbeddedKind
{
    /// <summary>A kind nothing reads, which is left out of the document.</summary>
    None,

    /// <summary>HTML and XHTML (<see cref="HtmlParser"/>).</summary>
    Html,

    /// <summary>A web page and its pictures in one file (MHT).</summary>
    WebArchive,

    /// <summary>
    /// A Word file (<see cref="EmbeddedWordFile"/>), zipped or in one XML file (<see cref="FlatPackage"/>).
    /// </summary>
    Word,

    /// <summary>Rich text, which is made a Word file of (<see cref="RtfImport"/>).</summary>
    Rtf,

    /// <summary>Text with no markup, which is made a Word file of (<see cref="PlainText"/>).</summary>
    Text
}
