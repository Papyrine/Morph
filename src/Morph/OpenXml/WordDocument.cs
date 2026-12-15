namespace Morph;

/// <summary>
/// A parsed Word document that can be exported to multiple formats without re-parsing the source.
/// Construct once from a path or stream, then call as many <c>ExportToXxx</c> methods as needed.
/// </summary>
/// <example>
/// <code>
/// var document = new WordDocument("report.docx");
/// File.WriteAllText("report.html", document.ExportToHtml());
/// File.WriteAllText("report.md",   document.ExportToMarkdown());
/// File.WriteAllBytes("report.pdf", document.ExportToPdf());   // via Morph.Pdf
/// </code>
/// </example>
public sealed class WordDocument
{
    internal ParsedDocument Document { get; }

    /// <summary>Loads a DOCX file from disk.</summary>
    /// <param name="docxPath">Path to the .docx file.</param>
    /// <param name="defaultFont">Optional default font family name override. When null, a
    /// customized <see cref="DefaultFontSettings.DefaultFont"/> is used, else the parser's
    /// built-in.</param>
    public WordDocument(string docxPath, string? defaultFont = null)
        : this(docxPath, defaultFont, Cancel.None)
    {
    }

    /// <summary>Loads a DOCX file from disk, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public WordDocument(string docxPath, string? defaultFont, Cancel cancel)
    {
        using var stream = File.OpenRead(docxPath);
        Document = Parse(stream, defaultFont, cancel);
    }

    /// <summary>Loads a DOCX from a stream.</summary>
    public WordDocument(Stream docxStream, string? defaultFont = null)
        : this(docxStream, defaultFont, Cancel.None)
    {
    }

    /// <summary>Loads a DOCX from a stream, stopping when <paramref name="cancel"/> is cancelled.</summary>
    public WordDocument(Stream docxStream, string? defaultFont, Cancel cancel) =>
        Document = Parse(docxStream, defaultFont, cancel);

    static ParsedDocument Parse(Stream docxStream, string? defaultFont, Cancel cancel) =>
        new DocumentParser(defaultFont ?? DefaultFontSettings.CustomizedDefaultFont, cancel: cancel).Parse(docxStream);

    /// <summary>Exports the document as a semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToHtml(new() { ... }) fills every parameter and wins over
    // the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the document as a semantic HTML fragment.</summary>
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
