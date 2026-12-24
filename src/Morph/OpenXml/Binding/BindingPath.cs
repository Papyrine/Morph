/// <summary>
/// What a content control shows (<c>w:dataBinding</c>, or <c>w15:dataBinding</c> on a control of formatted
/// text and on a repeating section): the node an XPath finds in one of the document's data stores.
/// </summary>
/// <param name="Path">The XPath.</param>
/// <param name="Prefixes">The prefixes it uses, as namespace declarations.</param>
/// <param name="StoreId">The store it is asked of, or null when any will do.</param>
/// <param name="IsRich">
/// Whether it is <c>w15:dataBinding</c>, whose node can hold formatted text as Flat OPC, and whose lines
/// stay lines.
/// </param>
sealed record BindingPath(string Path, string Prefixes, string? StoreId, bool IsRich)
{
    const string main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string word2013 = "http://schemas.microsoft.com/office/word/2012/wordml";

    /// <summary>What a control is bound to, or null when it is bound to nothing.</summary>
    public static BindingPath? Of(SdtProperties properties)
    {
        if (ElementOf(properties) is not { } binding ||
            binding.AttributeValue("xpath") is not { Length: > 0 } path)
        {
            return null;
        }

        var storeId = binding.AttributeValue("storeItemID");
        return new(
            path,
            binding.AttributeValue("prefixMappings") ?? "",
            string.IsNullOrWhiteSpace(storeId) ? null : storeId.Trim(),
            binding.NamespaceUri == word2013);
    }

    /// <summary>The element that says so.</summary>
    public static OpenXmlElement? ElementOf(SdtProperties properties) =>
        properties.ChildElements.FirstOrDefault(IsBinding);

    /// <summary>Whether an element is one of the two.</summary>
    public static bool IsBinding(OpenXmlElement element) =>
        element is { LocalName: "dataBinding", NamespaceUri: main or word2013 };
}
