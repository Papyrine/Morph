using System.Xml.XPath;

/// <summary>
/// Writes values to a document's data stores: into the node of a custom XML part a binding finds, and into
/// the property or the cover page's field one of Word's own stores stands for, whose part is made when the
/// file has none.
/// </summary>
/// <remarks>
/// One edit can change every bound control of a document. Their nodes are therefore all found in the stores as
/// they were read once, off one <see cref="BindingBudget"/>, which costs what the parse pays to show them, and
/// each part with a node to change is read to be changed, and written, once, in <see cref="Save"/>. Read again
/// for each control, a store of two megabytes was more than the budget by the eighth, and what was typed in the
/// rest was gone at the next parse.
/// </remarks>
sealed class DataStoreWriter(WordprocessingDocument document)
{
    static readonly NodeComparer nodes = new();

    readonly DataStores stores = new(document, new());
    readonly Dictionary<DataStore, Dictionary<XPathNavigator, string>> changes = [];

    /// <summary>
    /// Gives the node a binding finds first what <paramref name="change"/> makes of its text
    /// (<see cref="DataStores.ValueOf"/>), which is what an earlier change of the same edit made it.
    /// </summary>
    public void Change(BindingPath path, Func<string, string?> change)
    {
        var (found, store) = stores.NodeOf(path);
        if (store == null ||
            found is not BudgetedNavigator {Inner: { } node})
        {
            return;
        }

        var texts = changes.GetValueOrDefault(store);
        if ((texts?.GetValueOrDefault(node) ?? DataStores.TextOf(found)) is not { } text ||
            change(text) is not { } changed ||
            changed == text)
        {
            return;
        }

        if (texts == null)
        {
            texts = new(nodes);
            changes.Add(store, texts);
        }

        texts[node] = changed;
    }

    /// <summary>Writes the changes. A part that cannot be read is left as it is.</summary>
    public void Save()
    {
        foreach (var (store, texts) in changes)
        {
            try
            {
                var part = store.Part ?? Make(store.Words!);
                var xml = Load(part);
                if (store.Words == null)
                {
                    Set(xml, store.Document!, texts);
                }
                else
                {
                    SetProperties(xml, texts);
                }

                using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
                using var writer = XmlWriter.Create(
                    stream,
                    new()
                    {
                        Encoding = new UTF8Encoding(false),
                        NewLineHandling = NewLineHandling.Entitize
                    });
                xml.Save(writer);
            }
            catch (Exception exception) when (DataStores.IsUnreadable(exception))
            {
                // What cannot be read cannot be shown either
            }
        }
    }

    static XmlDocument Load(OpenXmlPart part)
    {
        var xml = new XmlDocument
        {
            PreserveWhitespace = true,
            XmlResolver = null
        };
        XmlNesting.Check(part);
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream, DataStores.Settings(BindingBudget.MaxXml));
        xml.Load(reader);
        return xml;
    }

    // The part as it was searched and as it is to be changed have the same elements in the same order, so one
    // walk through both finds every node: an XPath asked of the second would cost a search for each, and there
    // the step from a node to the one before it goes through all those before that.
    static void Set(XmlDocument xml, XPathDocument searched, Dictionary<XPathNavigator, string> texts)
    {
        var owners = texts.ToLookup(_ => ElementOf(_.Key), nodes);
        var changed = new List<(XmlElement Element, XPathNavigator Node, string Text)>();
        var elements = searched.CreateNavigator().SelectDescendants(XPathNodeType.Element, false);
        var held = xml.CreateNavigator()!.SelectDescendants(XPathNodeType.Element, false);
        while (elements.MoveNext() &&
               held.MoveNext())
        {
            foreach (var (node, text) in owners[elements.Current!])
            {
                changed.Add(((XmlElement) ((IHasXmlNode) held.Current!).GetNode(), node, text));
            }
        }

        foreach (var (element, node, text) in changed)
        {
            if (node.NodeType == XPathNodeType.Attribute)
            {
                element.SetAttribute(node.LocalName, node.NamespaceURI, text);
            }
            else
            {
                element.InnerText = text;
            }
        }
    }

    static XPathNavigator ElementOf(XPathNavigator node)
    {
        if (node.NodeType != XPathNodeType.Attribute)
        {
            return node;
        }

        var element = node.Clone();
        element.MoveToParent();
        return element;
    }

    // The elements of properties, made where the file has no value for them yet
    static void SetProperties(XmlDocument xml, Dictionary<XPathNavigator, string> texts)
    {
        var root = xml.DocumentElement!;
        foreach (var (node, text) in texts)
        {
            var held = root.ChildNodes.OfType<XmlElement>()
                .FirstOrDefault(_ => _.LocalName == node.LocalName && _.NamespaceURI == node.NamespaceURI);
            if (held == null)
            {
                held = xml.CreateElement(node.Prefix, node.LocalName, node.NamespaceURI);
                root.AppendChild(held);
            }

            held.InnerText = text;
        }
    }

    // The part one of Word's own stores is kept in, as Word makes it: the properties' own, and for a cover
    // page a custom XML part of the store's id.
    OpenXmlPart Make(WordStore store)
    {
        if (store.Id == DataStores.CoreId)
        {
            return Filled(document.AddCoreFilePropertiesPart(), store.Write(null));
        }

        if (store.Id == DataStores.ExtendedId)
        {
            return Filled(document.AddExtendedFilePropertiesPart(), store.Write(null));
        }

        var part = document.MainDocumentPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
        Filled(
            part.AddNewPart<CustomXmlPropertiesPart>(),
            $"""<ds:datastoreItem ds:itemID="{DataStores.CoverPageId}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>""");
        return Filled(part, store.Write(null));
    }

    static OpenXmlPart Filled(OpenXmlPart part, string xml)
    {
        using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
        stream.Write(Encoding.UTF8.GetBytes(xml));
        return part;
    }

    // Two navigators are alike when they are on the same node
    sealed class NodeComparer : IEqualityComparer<XPathNavigator>
    {
        public bool Equals(XPathNavigator? one, XPathNavigator? other) =>
            XPathNavigator.NavigatorComparer.Equals(one, other);

        public int GetHashCode(XPathNavigator node) =>
            XPathNavigator.NavigatorComparer.GetHashCode(node);
    }
}
