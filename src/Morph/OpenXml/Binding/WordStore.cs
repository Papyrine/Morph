using System.Xml.XPath;

/// <summary>
/// A data store Word keeps itself, for properties that have parts of their own: every element it has is there
/// whatever the file says.
/// </summary>
sealed record WordStore(
    string Id,
    string Prefix,
    string Root,
    string Namespace,
    (string Prefix, string Namespace, string Name)[] Elements)
{
    /// <summary>The store as a control's XPath sees it, with the values the file's own part has.</summary>
    public XPathDocument Read(XPathDocument? part)
    {
        var values = part?.CreateNavigator();
        using var reader = XmlReader.Create(new StringReader(Write(values?.MoveToChild(XPathNodeType.Element) == true ? values : null)));
        return new(reader, XmlSpace.Preserve);
    }

    /// <summary>The store's XML, each element with the value of its like under <paramref name="values"/>.</summary>
    public string Write(XPathNavigator? values)
    {
        var xml = new StringBuilder();
        using (var writer = XmlWriter.Create(
                   xml,
                   new()
                   {
                       OmitXmlDeclaration = true,
                       NewLineHandling = NewLineHandling.Entitize
                   }))
        {
            writer.WriteStartElement(Prefix, Root, Namespace);
            foreach (var (prefix, elementNamespace, name) in Elements)
            {
                writer.WriteStartElement(prefix, name, elementNamespace);
                var value = values?.Clone();
                if (value?.MoveToChild(name, elementNamespace) == true)
                {
                    writer.WriteString(value.Value);
                }

                writer.WriteEndElement();
            }

            writer.WriteEndElement();
        }

        return xml.ToString();
    }
}
