/// <summary>
/// Changes a parse makes to a document's tree. When there is a journal, how to undo each is added to it, to
/// be done in reverse order.
/// </summary>
readonly struct TreeChanges(List<Action>? restore)
{
    public void Remove(OpenXmlElement element)
    {
        if (restore == null)
        {
            element.Remove();
            return;
        }

        var parent = element.Parent!;
        var before = element.PreviousSibling();
        element.Remove();
        restore.Add(() => Insert(parent, before, element));
    }

    /// <summary>Puts an element after another of the parent's, or first of all when that is null.</summary>
    public void InsertAfter(OpenXmlElement parent, OpenXmlElement? before, OpenXmlElement element)
    {
        Insert(parent, before, element);
        restore?.Add(element.Remove);
    }

    /// <summary>Gives an attribute a value: the element's own of that name, or else a new one.</summary>
    public void SetAttribute(OpenXmlElement element, string prefix, string localName, string namespaceUri, string value)
    {
        var held = element.GetAttributes()
            .Where(_ => _.LocalName == localName && _.NamespaceUri == namespaceUri)
            .ToList();
        element.SetAttribute(new(prefix, localName, namespaceUri, value));
        restore?.Add(() =>
        {
            if (held.Count == 0)
            {
                element.RemoveAttribute(localName, namespaceUri);
                return;
            }

            element.SetAttribute(held[0]);
        });
    }

    static void Insert(OpenXmlElement parent, OpenXmlElement? before, OpenXmlElement element)
    {
        if (before == null)
        {
            parent.PrependChild(element);
            return;
        }

        parent.InsertAfter(element, before);
    }
}
