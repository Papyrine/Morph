namespace Morph;

/// <summary>
/// A parsed Excel workbook that can be exported to multiple formats without re-parsing the source.
/// </summary>
/// <example>
/// <code>
/// var workbook = new ExcelDocument("budget.xlsx");
/// File.WriteAllText("budget.html", workbook.ExportToHtml());
/// File.WriteAllText("budget.md",   workbook.ExportToMarkdown());
/// File.WriteAllBytes("budget.pdf", workbook.ExportToPdf());   // via Morph.Pdf
/// </code>
/// </example>
public sealed class ExcelDocument
{
    internal ParsedDocument Document { get; }

    /// <summary>Parses an XLSX file from disk.</summary>
    /// <param name="xlsxPath">The workbook to read.</param>
    /// <param name="defaultFont">Overrides the fallback family for text the workbook leaves unstyled.</param>
    /// <param name="fontDirectory">
    /// Restricts font resolution to this directory, as <see cref="ExportOptions.FontDirectory"/> does.
    /// It belongs on the PARSE rather than only on the export because Excel measures column widths in
    /// glyphs of the workbook's body font, so which face resolves decides the grid's geometry. Pass the
    /// same value here as on the export options, or the two passes will disagree.
    /// </param>
    /// <param name="fontFallback">
    /// Substitutes a family the directory does not hold, as <see cref="ExportOptions.FontFallback"/>
    /// does. It belongs on the parse for the same reason <paramref name="fontDirectory"/> does — it
    /// decides which face the column-width unit is measured from — and must match the export options
    /// just as closely.
    /// </param>
    public ExcelDocument(
        string xlsxPath,
        string? defaultFont = null,
        string? fontDirectory = null,
        Func<string, string?>? fontFallback = null)
        : this(xlsxPath, defaultFont, fontDirectory, fontFallback, Cancel.None)
    {
    }

    /// <summary>
    /// Parses an XLSX file from disk, stopping when <paramref name="cancel"/> is cancelled. The other
    /// parameters are the file overload's.
    /// </summary>
    public ExcelDocument(
        string xlsxPath,
        string? defaultFont,
        string? fontDirectory,
        Func<string, string?>? fontFallback,
        Cancel cancel)
    {
        using var stream = File.OpenRead(xlsxPath);
        Document = ExcelConverter.Parse(stream, defaultFont, fontDirectory, fontFallback, cancel: cancel);
    }

    /// <summary>Parses an XLSX stream.</summary>
    /// <param name="xlsxStream">The workbook to read.</param>
    /// <param name="defaultFont">Overrides the fallback family for text the workbook leaves unstyled.</param>
    /// <param name="fontDirectory">Restricts font resolution to this directory; see the file overload.</param>
    /// <param name="fontFallback">Substitutes a family the directory misses; see the file overload.</param>
    public ExcelDocument(
        Stream xlsxStream,
        string? defaultFont = null,
        string? fontDirectory = null,
        Func<string, string?>? fontFallback = null)
        : this(xlsxStream, defaultFont, fontDirectory, fontFallback, Cancel.None)
    {
    }

    /// <summary>
    /// Parses an XLSX stream, stopping when <paramref name="cancel"/> is cancelled. The other
    /// parameters are the file overload's.
    /// </summary>
    public ExcelDocument(
        Stream xlsxStream,
        string? defaultFont,
        string? fontDirectory,
        Func<string, string?>? fontFallback,
        Cancel cancel) =>
        Document = ExcelConverter.Parse(xlsxStream, defaultFont, fontDirectory, fontFallback, cancel: cancel);

    /// <summary>Exports the workbook as a normalized semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToHtml(new() { ... }) fills every parameter and wins over
    // the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the workbook as a normalized semantic HTML fragment.</summary>
    public string ExportToHtml(HtmlExportOptions? options) =>
        ExportToHtml(options, Cancel.None);

    /// <summary>
    /// Exports the workbook as an HTML file, in UTF-8 with no byte order mark. The HTML is written as
    /// the export goes rather than held as a string, so its length is limited only by
    /// <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the export fails or is cancelled.</remarks>
    public void ExportToHtml(string outputHtmlPath, HtmlExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToFile(outputHtmlPath, _ => HtmlExporter.Export(Document, options, _, cancel));

    /// <summary>
    /// Exports the workbook as HTML written to <paramref name="output"/>, in UTF-8 with no byte order
    /// mark. The HTML is written as the export goes rather than held as a string, so its length is
    /// limited only by <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the export fails or
    /// is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public void ExportToHtml(Stream output, HtmlExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToStream(output, _ => HtmlExporter.Export(Document, options, _, cancel));

    /// <summary>Exports the workbook as Markdown.</summary>
    public string ExportToMarkdown(MarkdownExportOptions? options = null, Cancel cancel = default) =>
        MarkdownExporter.Export(Document, options, cancel);

    // An overload with no cancel, so ExportToMarkdown(new() { ... }) fills every parameter and wins
    // over the overload that writes a file, which would otherwise make it ambiguous.
    /// <summary>Exports the workbook as Markdown.</summary>
    public string ExportToMarkdown(MarkdownExportOptions? options) =>
        ExportToMarkdown(options, Cancel.None);

    /// <summary>
    /// Exports the workbook as a Markdown file, in UTF-8 with no byte order mark. The Markdown is
    /// written as the export goes rather than held as a string, so its length is limited only by
    /// <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the export fails or is cancelled.</remarks>
    public void ExportToMarkdown(string outputMarkdownPath, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        TextOutput.ToFile(outputMarkdownPath, _ => MarkdownExporter.Export(Document, options, _, cancel));

    /// <summary>
    /// Exports the workbook as Markdown written to <paramref name="output"/>, in UTF-8 with no byte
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
