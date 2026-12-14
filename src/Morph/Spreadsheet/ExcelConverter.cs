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
        var document = Parse(xlsxStream, options);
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

        var document = Parse(xlsxStream, options);
        return PageSink.ToMemory(sink => RenderPages(document, options, sink));
    }

    /// <summary>Converts an XLSX file to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(string xlsxPath, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToHtml(stream, options, cancel);
    }

    /// <summary>Converts an XLSX stream to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(Stream xlsxStream, HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Parse(xlsxStream, options), options, cancel);

    /// <summary>Converts an XLSX file to Markdown.</summary>
    public static string ConvertToMarkdown(string xlsxPath, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(xlsxPath);
        return ConvertToMarkdown(stream, options, cancel);
    }

    /// <summary>Converts an XLSX stream to Markdown.</summary>
    public static string ConvertToMarkdown(Stream xlsxStream, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        MarkdownExporter.Export(Parse(xlsxStream, options), options, cancel);

    /// <summary>
    /// Parses a workbook. The font settings are needed at PARSE time, not only at render time:
    /// Excel's column-width unit is a glyph of the workbook's body font, so the grid's geometry —
    /// and through it the fit-to-page scale and the page count — depends on which face resolves.
    /// That includes <see cref="ExportOptions.FontFallback"/>: it is what decides the face for a
    /// family the directory does not hold, which is the common case for a substituting caller.
    /// </summary>
    internal static ParsedDocument Parse(Stream xlsxStream, ExportOptions? options) =>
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
            options?.PrintTime);

    internal static ParsedDocument Parse(
        Stream xlsxStream,
        string? defaultFont,
        string? fontDirectory,
        Func<string, string?>? fontFallback = null,
        bool? useLetterPageSize = null,
        bool onePagePerSheet = false,
        CultureInfo? culture = null,
        DateTime? printTime = null) =>
        new SpreadsheetParser(defaultFont ?? DefaultFontSettings.DefaultFont, fontDirectory, fontFallback, useLetterPageSize, onePagePerSheet, culture, printTime)
            .Parse(xlsxStream);

    /// <summary>
    /// Renders a parsed workbook, invoking <paramref name="pageCallback"/> for each page.
    /// </summary>
    /// <returns>Number of pages produced.</returns>
    private protected abstract int RenderPages(ParsedDocument document, ImageExportOptions options, Action<Action<Stream>> pageCallback);
}
