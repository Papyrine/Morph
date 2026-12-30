namespace Morph;

/// <summary>
/// The styles and lists a document has for the files embedded in it, by what Word knows them by: a style by
/// its kind and name, a list by its <c>w:nsid</c>. A file's own that the document has none of join them, and
/// a later file that names one is set in the first file's.
/// </summary>
sealed class EmbeddedStyles
{
    readonly Dictionary<(StyleValues Type, string Name), StyleLook> byName = [];

    /// <summary>The style of a paragraph that names none. Null where the document has no such style.</summary>
    public StyleLook? DefaultParagraph { get; init; }

    /// <summary>What a paragraph and a run come to with no style at all.</summary>
    public required StyleLook Unstyled { get; init; }

    public Dictionary<string, (int AbstractId, Dictionary<int, NumberingLevelDefinition> Levels)> Lists { get; } =
        new(StringComparer.OrdinalIgnoreCase);

    public StyleLook? Find(Style style) =>
        byName.GetValueOrDefault(Key(style));

    public void Add(Style style, StyleLook look) =>
        byName.TryAdd(Key(style), look);

    // Word tells two styles of its own apart by the letters of their names alone, and two of an author's by
    // their case as well (2026-12-24): "SHOUTED" in a file is not the document's "Shouted".
    static (StyleValues Type, string Name) Key(Style style)
    {
        var name = style.StyleName?.Val?.Value ?? style.StyleId?.Value ?? "";
        var lower = name.ToLowerInvariant();
        return (style.Type?.Value ?? StyleValues.Paragraph, IsBuiltIn(lower) ? lower : name);
    }

    static bool IsBuiltIn(string name)
    {
        var letters = name.TrimEnd("0123456789").TrimEnd();
        return builtIn.Contains(letters.ToString());
    }

    static readonly HashSet<string> builtIn =
    [
        with(StringComparer.Ordinal),
        "normal",
        "heading",
        "title",
        "subtitle",
        "toc",
        "toc heading",
        "index",
        "header",
        "footer",
        "caption",
        "quote",
        "intense quote",
        "strong",
        "emphasis",
        "hyperlink",
        "no spacing",
        "list",
        "list paragraph",
        "list bullet",
        "list number",
        "list continue",
        "body text",
        "body text indent",
        "footnote text",
        "footnote reference",
        "endnote text",
        "endnote reference",
        "page number",
        "plain text",
        "normal (web)",
        "table grid",
        "normal table",
        "default paragraph font",
        "no list"
    ];
}
