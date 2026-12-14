namespace Morph;

/// <summary>
/// What the HTML export writes for a page-numbering field (<c>PAGE</c>, <c>NUMPAGES</c>,
/// <c>SECTIONPAGES</c>). A <c>PAGEREF</c> — a contents entry's number — always keeps Word's.
/// </summary>
public enum HtmlPageFields
{
    /// <summary>The field worked out over the one page the export reflows into: "Page 1 of 1".</summary>
    OnePage,

    /// <summary>The result Word last stored for the field.</summary>
    Cached,

    /// <summary>Nothing: the text around the field stays.</summary>
    Omitted
}
