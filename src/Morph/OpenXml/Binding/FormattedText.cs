/// <summary>
/// The formatted text of a <c>w15:dataBinding</c>'s node: a whole Word file as Flat OPC, whose body is the
/// text.
/// </summary>
static class FormattedText
{
    static readonly XNamespace main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>
    /// A node's file with what a control now holds for its body, or null when the file cannot be read. What
    /// names a part of the document, which that file has not, is left out.
    /// </summary>
    public static string? WithBody(string value, OpenXmlElement content)
    {
        try
        {
            using var reader = XmlReader.Create(new StringReader(value), DataStores.Settings(value.Length));
            var package = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
            if (package.Descendants(main + "body").FirstOrDefault() is not { } body)
            {
                return null;
            }

            var copy = content.CloneNode(true);
            ForeignMarkup.Remove(copy);
            var held = XElement.Parse(copy.OuterXml, LoadOptions.PreserveWhitespace);
            var section = body.Element(main + "sectPr");
            var blocks = held.Elements().Where(_ => _.Name == main + "p" || _.Name == main + "tbl").ToList();
            body.ReplaceNodes(
                blocks.Count > 0 ? blocks : new XElement(main + "p", held.Nodes()),
                section);
            return package.Declaration + package.ToString(SaveOptions.DisableFormatting);
        }
        catch (XmlException)
        {
            return null;
        }
    }
}
