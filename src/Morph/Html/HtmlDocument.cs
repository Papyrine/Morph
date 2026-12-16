namespace Morph;

/// <summary>
/// A parsed HTML document that can be exported to multiple formats without re-parsing the source.
/// Use <see cref="LoadAsync"/> to construct (HTML parsing is async via AngleSharp), then call as
/// many <c>ExportToXxx</c> methods as needed.
/// </summary>
/// <example>
/// <code>
/// var document = await HtmlDocument.LoadAsync(html);
/// File.WriteAllText("page.html", document.ExportToHtml());
/// File.WriteAllText("page.md",   document.ExportToMarkdown());
/// File.WriteAllBytes("page.pdf", document.ExportToPdf());   // via Morph.Pdf
/// </code>
/// </example>
public sealed class HtmlDocument
{
    internal ParsedDocument Document { get; }

    HtmlDocument(ParsedDocument document) => Document = document;

    /// <summary>Parses an HTML string. Asynchronous because the underlying AngleSharp parser is.</summary>
    public static async Task<HtmlDocument> LoadAsync(string html, Cancel cancel = default)
    {
        var elements = await HtmlParser.Parse(html, cancel);
        return new(
            new()
            {
                PageSettings = new()
                {
                    WidthPoints = DefaultPageSize.WidthPoints,
                    HeightPoints = DefaultPageSize.HeightPoints,
                    MarginTop = 72,
                    MarginBottom = 72,
                    MarginLeft = 72,
                    MarginRight = 72
                },
                Elements = elements
            });
    }

    /// <summary>Exports the document as a normalized semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToHtml(new() { ... }) fills every parameter and wins over
    // the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the document as a normalized semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options) =>
        ExportToHtml(options, Cancel.None);

    /// <summary>
    /// Exports the document as an HTML file, in UTF-8 with no byte order mark. The HTML is written as
    /// the export goes rather than held as a string, so its length is limited only by
    /// <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the export fails or is cancelled.</remarks>
    public void ExportToHtml(string outputHtmlPath, HtmlExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToFile(outputHtmlPath, _ => HtmlExporter.Export(Document, options, _, cancel));

    /// <summary>
    /// Exports the document as HTML written to <paramref name="output"/>, in UTF-8 with no byte order
    /// mark. The HTML is written as the export goes rather than held as a string, so its length is
    /// limited only by <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the export fails or
    /// is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public void ExportToHtml(Stream output, HtmlExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToStream(output, _ => HtmlExporter.Export(Document, options, _, cancel));

    /// <summary>Exports the document as Markdown.</summary>
    public string ExportToMarkdown(MarkdownExportOptions? options = null, Cancel cancel = default) =>
        MarkdownExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToMarkdown(new() { ... }) fills every parameter and wins
    // over the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the document as Markdown.</summary>
    public string ExportToMarkdown(MarkdownExportOptions? options) =>
        ExportToMarkdown(options, Cancel.None);

    /// <summary>
    /// Exports the document as a Markdown file, in UTF-8 with no byte order mark. The Markdown is
    /// written as the export goes rather than held as a string, so its length is limited only by
    /// <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the export fails or is cancelled.</remarks>
    public void ExportToMarkdown(string outputMarkdownPath, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToFile(outputMarkdownPath, _ => MarkdownExporter.Export(Document, options, _, cancel));

    /// <summary>
    /// Exports the document as Markdown written to <paramref name="output"/>, in UTF-8 with no byte
    /// order mark. The Markdown is written as the export goes rather than held as a string, so its
    /// length is limited only by <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the export fails or
    /// is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public void ExportToMarkdown(Stream output, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToStream(output, _ => MarkdownExporter.Export(Document, options, _, cancel));
}
