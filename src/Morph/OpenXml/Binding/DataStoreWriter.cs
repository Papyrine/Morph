using System.Xml.XPath;

/// <summary>
/// Writes values to a document's data stores: into the node of a custom XML part a binding finds, and into
/// the property or the cover page's field one of Word's own stores stands for, whose part is made when the
/// file has none.
/// </summary>
sealed class DataStoreWriter(WordprocessingDocument document)
{
    readonly BindingBudget budget = new();

    /// <summary>The text of the node a binding finds first (<see cref="DataStores.ValueOf"/>).</summary>
    public string? ValueOf(BindingPath path) =>
        new DataStores(document, budget).ValueOf(path);

    /// <summary>Gives it another. Nothing is written when the part cannot be read.</summary>
    public void Write(BindingPath path, string value)
    {
        // Read again for each value: the one before it may have changed the part
        var (node, store) = new DataStores(document, budget).NodeOf(path);
        if (node == null ||
            store == null)
        {
            return;
        }

        try
        {
            var part = store.Part ?? Make(store.Words!);
            var xml = Load(part);
            var found = store.Words == null
                ? Find(xml, path)
                : Property(xml, node);
            switch (found)
            {
                case XmlAttribute attribute:
                    attribute.Value = value;
                    break;
                case XmlElement element:
                    element.InnerText = value;
                    break;
                default:
                    return;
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
        catch (Exception exception) when (DataStores.IsUnreadable(exception) || exception is XPathException)
        {
            // What cannot be read cannot be shown either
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

    XmlNode? Find(XmlDocument xml, BindingPath path)
    {
        if (DataStores.Compile(path) is not { } expression)
        {
            return null;
        }

        var nodes = new BudgetedNavigator(xml.CreateNavigator()!, budget).Select(expression);
        return nodes.MoveNext() && nodes.Current is BudgetedNavigator {Inner: IHasXmlNode found}
            ? found.GetNode()
            : null;
    }

    // The element of a property, made where the file has no value for it yet
    static XmlElement? Property(XmlDocument xml, XPathNavigator node)
    {
        if (xml.DocumentElement is not { } root)
        {
            return null;
        }

        var held = root.ChildNodes.OfType<XmlElement>()
            .FirstOrDefault(_ => _.LocalName == node.LocalName && _.NamespaceURI == node.NamespaceURI);
        if (held == null)
        {
            held = xml.CreateElement(node.Prefix, node.LocalName, node.NamespaceURI);
            root.AppendChild(held);
        }

        return held;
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
}
