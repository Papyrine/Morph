/// <summary>
/// What a document says about itself: its title and other core properties, and the language its
/// text is in. The HTML export writes these into the document's head.
/// </summary>
sealed record DocumentMetadata
{
    /// <summary>The title (<c>dc:title</c> in the core properties).</summary>
    public string? Title { get; init; }

    /// <summary>The subject (<c>dc:subject</c>).</summary>
    public string? Subject { get; init; }

    /// <summary>The author (<c>dc:creator</c>).</summary>
    public string? Author { get; init; }

    /// <summary>The description, Word's Comments box (<c>dc:description</c>).</summary>
    public string? Description { get; init; }

    /// <summary>The keywords, Word's Tags box (<c>cp:keywords</c>).</summary>
    public string? Keywords { get; init; }

    /// <summary>
    /// The language of the document's text as a BCP 47 tag ("en-US"): the default run properties'
    /// <c>w:lang</c>, else the language Word set the theme's fonts for (<c>w:themeFontLang</c>).
    /// </summary>
    public string? Language { get; init; }

    /// <summary>
    /// The custom properties (File › Properties › Custom), by name, as text. The order is the
    /// document's.
    /// </summary>
    public IReadOnlyList<KeyValuePair<string, string>> CustomProperties { get; init; } = [];
}
