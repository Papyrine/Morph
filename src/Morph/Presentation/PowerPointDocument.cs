namespace Morph;

/// <summary>
/// A parsed PowerPoint presentation that can be exported to multiple formats without re-parsing the
/// source. Construct once, then call as many <c>ExportToXxx</c> methods as needed.
/// </summary>
/// <example>
/// <code>
/// var deck = new PowerPointDocument("slides.pptx");
/// File.WriteAllText("slides.html", deck.ExportToHtml());
/// File.WriteAllText("slides.md",   deck.ExportToMarkdown());
/// File.WriteAllBytes("slides.pdf", deck.ExportToPdf());   // via Morph.Pdf
/// </code>
/// </example>
public sealed class PowerPointDocument
{
    internal ParsedDocument Document { get; }

    /// <summary>Parses a PPTX file from disk.</summary>
    public PowerPointDocument(string pptxPath, string? defaultFont = null)
        : this(pptxPath, defaultFont, Cancel.None)
    {
    }

    /// <summary>Parses a PPTX file from disk, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public PowerPointDocument(string pptxPath, string? defaultFont, Cancel cancel)
    {
        using var stream = File.OpenRead(pptxPath);
        Document = PowerPointConverter.Parse(stream, defaultFont, cancel: cancel);
    }

    /// <summary>Parses a PPTX stream.</summary>
    public PowerPointDocument(Stream pptxStream, string? defaultFont = null)
        : this(pptxStream, defaultFont, Cancel.None)
    {
    }

    /// <summary>Parses a PPTX stream, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public PowerPointDocument(Stream pptxStream, string? defaultFont, Cancel cancel) =>
        Document = PowerPointConverter.Parse(pptxStream, defaultFont, cancel: cancel);

    /// <summary>Exports the deck as a normalized semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToHtml(new() { ... }) fills every parameter and wins over
    // the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the deck as a normalized semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options) =>
        ExportToHtml(options, Cancel.None);

    /// <summary>
    /// Exports the deck as an HTML file, in UTF-8 with no byte order mark. The HTML is written as the
    /// export goes rather than held as a string, so its length is limited only by
    /// <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the export fails or is cancelled.</remarks>
    public void ExportToHtml(string outputHtmlPath, HtmlExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToFile(outputHtmlPath, _ => HtmlExporter.Export(Document, options, _, cancel));

    /// <summary>
    /// Exports the deck as HTML written to <paramref name="output"/>, in UTF-8 with no byte order
    /// mark. The HTML is written as the export goes rather than held as a string, so its length is
    /// limited only by <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the export fails or
    /// is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public void ExportToHtml(Stream output, HtmlExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToStream(output, _ => HtmlExporter.Export(Document, options, _, cancel));

    /// <summary>Exports the deck as Markdown.</summary>
    public string ExportToMarkdown(MarkdownExportOptions? options = null, Cancel cancel = default) =>
        MarkdownExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToMarkdown(new() { ... }) fills every parameter and wins
    // over the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the deck as Markdown.</summary>
    public string ExportToMarkdown(MarkdownExportOptions? options) =>
        ExportToMarkdown(options, Cancel.None);

    /// <summary>
    /// Exports the deck as a Markdown file, in UTF-8 with no byte order mark. The Markdown is
    /// written as the export goes rather than held as a string, so its length is limited only by
    /// <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the export fails or is cancelled.</remarks>
    public void ExportToMarkdown(string outputMarkdownPath, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToFile(outputMarkdownPath, _ => MarkdownExporter.Export(Document, options, _, cancel));

    /// <summary>
    /// Exports the deck as Markdown written to <paramref name="output"/>, in UTF-8 with no byte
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
