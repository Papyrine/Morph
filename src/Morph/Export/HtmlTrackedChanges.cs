namespace Morph;

/// <summary>How the HTML export writes text a tracked change inserted or deleted.</summary>
public enum HtmlTrackedChanges
{
    /// <summary>As Word prints it with markup shown: recoloured, an insertion underlined and a deletion struck through.</summary>
    Printed,

    /// <summary>
    /// In <c>&lt;ins&gt;</c> and <c>&lt;del&gt;</c>, in the text's own look, so the changes are
    /// marked as insertions and deletions rather than only drawn as them.
    /// </summary>
    Markup,

    /// <summary>As though every change were accepted: insertions as plain text, deletions left out.</summary>
    Accepted,

    /// <summary>As though every change were rejected: deletions as plain text, insertions left out.</summary>
    Rejected
}
