using OoxmlEmbeddedObject = DocumentFormat.OpenXml.Wordprocessing.EmbeddedObject;
using W14 = DocumentFormat.OpenXml.Office2010.Word;

/// <summary>
/// Markup that names something of the part it was written in: a picture or a link by its relationship, a list
/// by its number, a note, a comment. Copied into another part it would name whatever has that id there.
/// </summary>
static class ForeignMarkup
{
    const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>
    /// Whether blocks hold any whose loss would show: a picture, an object, a list or a note.
    /// </summary>
    public static bool Shows(IEnumerable<OpenXmlElement> blocks) =>
        blocks.SelectMany(_ => _.Descendants()).Any(_ => IsShown(_) || NamesPart(_));

    /// <summary>Takes it out of a block, whose text stays, a link's too.</summary>
    public static void Remove(OpenXmlElement block)
    {
        var foreign = block.Descendants()
            .Where(_ => IsShown(_) || IsAnchor(_) || NamesPart(_))
            .ToList();
        foreach (var element in foreign)
        {
            element.Remove();
        }

        foreach (var link in block.Descendants<Hyperlink>())
        {
            link.Id = null;
        }
    }

    /// <summary>
    /// Takes out of a copy of a block what can stand in a document once: the anchors of its bookmarks and
    /// comments, and the end of a section.
    /// </summary>
    public static void RemoveAnchors(OpenXmlElement block)
    {
        foreach (var element in block.Descendants().Where(IsAnchor).ToList())
        {
            element.Remove();
        }
    }

    static bool IsShown(OpenXmlElement element) =>
        element is NumberingProperties or
            Drawing or
            Picture or
            OoxmlEmbeddedObject or
            W14.ContentPart or
            FootnoteReference or
            EndnoteReference;

    static bool IsAnchor(OpenXmlElement element) =>
        element is SectionProperties or
            BookmarkStart or
            BookmarkEnd or
            CommentRangeStart or
            CommentRangeEnd or
            CommentReference;

    static bool NamesPart(OpenXmlElement element) =>
        element is not Hyperlink &&
        element.HasAttributes &&
        element.GetAttributes().Any(_ => _.NamespaceUri == relationships);
}
