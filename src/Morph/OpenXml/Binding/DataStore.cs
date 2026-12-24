using System.Xml.XPath;

/// <summary>
/// One of a document's data stores: a custom XML part, or one of the three Word keeps itself
/// (<see cref="DataStores"/>).
/// </summary>
/// <param name="id">The id a control names it by, or null for a part that has none.</param>
/// <param name="load">Reads it, once, the first time it is asked.</param>
/// <param name="part">The part its nodes are in, or null when it is Word's own and the file has no part for it.</param>
/// <param name="words">What it holds, when it is one of Word's own.</param>
sealed class DataStore(string? id, Func<XPathDocument?> load, OpenXmlPart? part, WordStore? words = null)
{
    XPathDocument? document;
    bool loaded;

    public string? Id => id;

    public OpenXmlPart? Part => part;

    public WordStore? Words => words;

    /// <summary>Its XML, or null when that cannot be read, which finds nothing in it.</summary>
    public XPathDocument? Document
    {
        get
        {
            if (!loaded)
            {
                loaded = true;
                document = load();
            }

            return document;
        }
    }
}
