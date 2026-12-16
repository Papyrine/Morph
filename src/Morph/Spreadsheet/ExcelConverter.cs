namespace Morph;

/// <summary>
/// Abstract base for the XLSX → raster converters (<c>SkiaExcelConverter</c> and
/// <c>ImageSharpExcelConverter</c>). Also exposes the backend-free text exporters for callers that
/// only need HTML or Markdown out of a workbook. For multi-format export from a single parse, see
/// <see cref="ExcelDocument"/>.
///
/// Pages come from the print layout rather than the sheet: a long sheet paginates downward, and each
/// visible sheet starts a new page with its own paper size and orientation.
/// <see cref="SheetPagination.OnePagePerSheet"/> on <see cref="ImageExportOptions.SheetPagination"/>
/// draws each sheet whole instead, as one image.
/// </summary>
public abstract class ExcelConverter
{
    /// <summary>Converts an XLSX file to PNG images saved to <paramref name="outputDirectory"/>.</summary>
    public ConversionResult ConvertToImages(string xlsxPath, string outputDirectory, ImageExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToImages(stream, outputDirectory, options, cancel);
    }

    /// <summary>Converts an XLSX stream to PNG images saved to <paramref name="outputDirectory"/>.</summary>
    public ConversionResult ConvertToImages(Stream xlsxStream, string outputDirectory, ImageExportOptions? options = null, Cancel cancel = default)
    {
        options = (options ?? new()) with
        {
            Cancellation = cancel
        };
        cancel.ThrowIfCancellationRequested();
        DefaultFontSettings.MarkRenderOccurred();
        var document = Parse(xlsxStream, options, cancel);
        return PageSink.ToDirectory(
            outputDirectory,
            sink => RenderPages(document, options, sink));
    }

    /// <summary>Converts an XLSX file to PNG image data in memory.</summary>
    public IReadOnlyList<byte[]> ConvertToImageData(string xlsxPath, ImageExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToImageData(stream, options, cancel);
    }

    /// <summary>Converts an XLSX stream to PNG image data in memory.</summary>
    public IReadOnlyList<byte[]> ConvertToImageData(Stream xlsxStream, ImageExportOptions? options = null, Cancel cancel = default)
    {
        options = (options ?? new()) with
        {
            Cancellation = cancel
        };
        cancel.ThrowIfCancellationRequested();
        DefaultFontSettings.MarkRenderOccurred();

        var document = Parse(xlsxStream, options, cancel);
        return PageSink.ToMemory(sink => RenderPages(document, options, sink));
    }

    /// <summary>Converts an XLSX file to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(string xlsxPath, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToHtml(stream, options, cancel);
    }

    // An overload with no cancel, so ConvertToHtml(xlsxPath, new() { ... }) fills every parameter
    // and wins over the overload that writes a file, which would otherwise make it ambiguous. The
    // same goes for each of these.
    /// <summary>Converts an XLSX file to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(string xlsxPath, HtmlExportOptions? options) =>
        ConvertToHtml(xlsxPath, options, Cancel.None);

    /// <summary>Converts an XLSX stream to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(Stream xlsxStream, HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Parse(xlsxStream, options, cancel), options, cancel);

    /// <summary>Converts an XLSX stream to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(Stream xlsxStream, HtmlExportOptions? options) =>
        ConvertToHtml(xlsxStream, options, Cancel.None);

    /// <summary>
    /// Converts an XLSX file to an HTML file, in UTF-8 with no byte order mark. The HTML is written as
    /// the export goes rather than held as a string, so its length is limited only by
    /// <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the conversion fails or is cancelled.</remarks>
    public static void ConvertToHtml(string xlsxPath, string outputHtmlPath, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        var document = Read(xlsxPath, options, cancel);
        TextOutput.ToFile(outputHtmlPath, _ => HtmlExporter.Export(document, options, _, cancel));
    }

    /// <summary>
    /// Converts an XLSX stream to HTML written to <paramref name="output"/>, in UTF-8 with no byte
    /// order mark. The HTML is written as the export goes rather than held as a string, so its length
    /// is limited only by <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the conversion fails
    /// or is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public static void ConvertToHtml(Stream xlsxStream, Stream output, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        var document = Parse(xlsxStream, options, cancel);
        TextOutput.ToStream(output, _ => HtmlExporter.Export(document, options, _, cancel));
    }

    /// <summary>Converts an XLSX file to Markdown.</summary>
    public static string ConvertToMarkdown(string xlsxPath, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToMarkdown(stream, options, cancel);
    }

    // An overload with no cancel, so ConvertToMarkdown(xlsxPath, new() { ... }) fills every
    // parameter and wins over the overload that writes a file, which would otherwise make it
    // ambiguous. The same goes for each of these.
    /// <summary>Converts an XLSX file to Markdown.</summary>
    public static string ConvertToMarkdown(string xlsxPath, MarkdownExportOptions? options) =>
        ConvertToMarkdown(xlsxPath, options, Cancel.None);

    /// <summary>Converts an XLSX stream to Markdown.</summary>
    public static string ConvertToMarkdown(Stream xlsxStream, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        MarkdownExporter.Export(Parse(xlsxStream, options, cancel), options, cancel);

    /// <summary>Converts an XLSX stream to Markdown.</summary>
    public static string ConvertToMarkdown(Stream xlsxStream, MarkdownExportOptions? options) =>
        ConvertToMarkdown(xlsxStream, options, Cancel.None);

    /// <summary>
    /// Converts an XLSX file to a Markdown file, in UTF-8 with no byte order mark. The Markdown is
    /// written as the export goes rather than held as a string, so its length is limited only by
    /// <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the conversion fails or is cancelled.</remarks>
    public static void ConvertToMarkdown(string xlsxPath, string outputMarkdownPath, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        var document = Read(xlsxPath, options, cancel);
        TextOutput.ToFile(outputMarkdownPath, _ => MarkdownExporter.Export(document, options, _, cancel));
    }

    /// <summary>
    /// Converts an XLSX stream to Markdown written to <paramref name="output"/>, in UTF-8 with no
    /// byte order mark. The Markdown is written as the export goes rather than held as a string, so
    /// its length is limited only by <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the conversion fails
    /// or is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public static void ConvertToMarkdown(Stream xlsxStream, Stream output, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        var document = Parse(xlsxStream, options, cancel);
        TextOutput.ToStream(output, _ => MarkdownExporter.Export(document, options, _, cancel));
    }

    // The workbook an HTML or Markdown export of a file converts.
    static ParsedDocument Read(string xlsxPath, ExportOptions? options, Cancel cancel)
    {
        using var stream = File.OpenRead(xlsxPath);
        return Parse(stream, options, cancel);
    }

    /// <summary>
    /// Parses a workbook. The font settings are needed at PARSE time, not only at render time:
    /// Excel's column-width unit is a glyph of the workbook's body font, so the grid's geometry —
    /// and through it the fit-to-page scale and the page count — depends on which face resolves.
    /// That includes <see cref="ExportOptions.FontFallback"/>: it is what decides the face for a
    /// family the directory does not hold, which is the common case for a substituting caller.
    /// </summary>
    internal static ParsedDocument Parse(Stream xlsxStream, ExportOptions? options, Cancel cancel = default) =>
        Parse(
            xlsxStream,
            options?.DefaultFont,
            options?.FontDirectory,
            options?.FontFallback,
            options?.UseLetterPageSize,
            // Decided at parse time, as the paper is: a sheet's page is part of the model the layout
            // is handed, not something a painter can change afterwards
            options is ImageExportOptions {SheetPagination: SheetPagination.OnePagePerSheet},
            options?.Culture,
            options?.PrintTime,
            cancel);

    internal static ParsedDocument Parse(
        Stream xlsxStream,
        string? defaultFont,
        string? fontDirectory,
        Func<string, string?>? fontFallback = null,
        bool? useLetterPageSize = null,
        bool onePagePerSheet = false,
        CultureInfo? culture = null,
        DateTime? printTime = null,
        Cancel cancel = default) =>
        new SpreadsheetParser(defaultFont ?? DefaultFontSettings.DefaultFont, fontDirectory, fontFallback, useLetterPageSize, onePagePerSheet, culture, printTime, cancel)
            .Parse(xlsxStream);

    /// <summary>
    /// Renders a parsed workbook, invoking <paramref name="pageCallback"/> for each page.
    /// </summary>
    /// <returns>Number of pages produced.</returns>
    private protected abstract int RenderPages(ParsedDocument document, ImageExportOptions options, Action<Action<Stream>> pageCallback);
}
