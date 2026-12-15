namespace Morph;

/// <summary>
/// Abstract base for the PPTX → raster converters (<c>SkiaPowerPointConverter</c> and
/// <c>ImageSharpPowerPointConverter</c>). Also exposes the backend-free text exporters
/// (<see cref="ConvertToHtml(string, HtmlExportOptions?, Cancel)"/>, <see cref="ConvertToMarkdown(string, MarkdownExportOptions?, Cancel)"/>)
/// for callers that only need HTML or Markdown out of a deck. For multi-format export from a single
/// parse, see <see cref="PowerPointDocument"/>.
///
/// One rendered page per slide, in <c>p:sldIdLst</c> order.
/// </summary>
public abstract class PowerPointConverter
{
    /// <summary>Converts a PPTX file to PNG images saved to <paramref name="outputDirectory"/>, one per slide.</summary>
    public ConversionResult ConvertToImages(string pptxPath, string outputDirectory, ImageExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(pptxPath);
        return ConvertToImages(stream, outputDirectory, options, cancel);
    }

    /// <summary>Converts a PPTX stream to PNG images saved to <paramref name="outputDirectory"/>, one per slide.</summary>
    public ConversionResult ConvertToImages(Stream pptxStream, string outputDirectory, ImageExportOptions? options = null, Cancel cancel = default)
    {
        options = (options ?? new()) with
        {
            Cancellation = cancel
        };
        cancel.ThrowIfCancellationRequested();
        DefaultFontSettings.MarkRenderOccurred();
        var document = Parse(pptxStream, options.DefaultFont, options.Culture, cancel);
        return PageSink.ToDirectory(
            outputDirectory,
            sink => RenderPages(document, options, sink));
    }

    /// <summary>Converts a PPTX file to PNG image data in memory, one entry per slide.</summary>
    public IReadOnlyList<byte[]> ConvertToImageData(string pptxPath, ImageExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(pptxPath);
        return ConvertToImageData(stream, options, cancel);
    }

    /// <summary>Converts a PPTX stream to PNG image data in memory, one entry per slide.</summary>
    public IReadOnlyList<byte[]> ConvertToImageData(Stream pptxStream, ImageExportOptions? options = null, Cancel cancel = default)
    {
        options = (options ?? new()) with
        {
            Cancellation = cancel
        };
        cancel.ThrowIfCancellationRequested();
        DefaultFontSettings.MarkRenderOccurred();

        var document = Parse(pptxStream, options.DefaultFont, options.Culture, cancel);
        return PageSink.ToMemory(sink => RenderPages(document, options, sink));
    }

    /// <summary>Converts a PPTX file to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(string pptxPath, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(pptxPath);
        return ConvertToHtml(stream, options, cancel);
    }

    // An overload with no cancel, so ConvertToHtml(pptxPath, new() { ... }) fills every parameter
    // and wins over the overload that writes a file, which would otherwise make it ambiguous. The
    // same goes for each of these.
    /// <summary>Converts a PPTX file to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(string pptxPath, HtmlExportOptions? options) =>
        ConvertToHtml(pptxPath, options, Cancel.None);

    /// <summary>Converts a PPTX stream to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(Stream pptxStream, HtmlExportOptions? options = null, Cancel cancel = default) =>
        HtmlExporter.Export(Read(pptxStream, options, cancel), options, cancel);

    /// <summary>Converts a PPTX stream to a normalized semantic HTML fragment.</summary>
    public static string ConvertToHtml(Stream pptxStream, HtmlExportOptions? options) =>
        ConvertToHtml(pptxStream, options, Cancel.None);

    /// <summary>
    /// Converts a PPTX file to an HTML file, in UTF-8 with no byte order mark. The HTML is written as
    /// the export goes rather than held as a string, so its length is limited only by
    /// <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the conversion fails or is cancelled.</remarks>
    public static void ConvertToHtml(string pptxPath, string outputHtmlPath, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        var document = Read(pptxPath, options, cancel);
        TextOutput.ToFile(outputHtmlPath, _ => HtmlExporter.Export(document, options, _, cancel));
    }

    /// <summary>
    /// Converts a PPTX stream to HTML written to <paramref name="output"/>, in UTF-8 with no byte
    /// order mark. The HTML is written as the export goes rather than held as a string, so its length
    /// is limited only by <see cref="HtmlExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the conversion fails
    /// or is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public static void ConvertToHtml(Stream pptxStream, Stream output, HtmlExportOptions? options = null, Cancel cancel = default)
    {
        var document = Read(pptxStream, options, cancel);
        TextOutput.ToStream(output, _ => HtmlExporter.Export(document, options, _, cancel));
    }

    /// <summary>Converts a PPTX file to Markdown.</summary>
    public static string ConvertToMarkdown(string pptxPath, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        using var stream = File.OpenRead(pptxPath);
        return ConvertToMarkdown(stream, options, cancel);
    }

    // An overload with no cancel, so ConvertToMarkdown(pptxPath, new() { ... }) fills every
    // parameter and wins over the overload that writes a file, which would otherwise make it
    // ambiguous. The same goes for each of these.
    /// <summary>Converts a PPTX file to Markdown.</summary>
    public static string ConvertToMarkdown(string pptxPath, MarkdownExportOptions? options) =>
        ConvertToMarkdown(pptxPath, options, Cancel.None);

    /// <summary>Converts a PPTX stream to Markdown.</summary>
    public static string ConvertToMarkdown(Stream pptxStream, MarkdownExportOptions? options = null, Cancel cancel = default) =>
        MarkdownExporter.Export(Read(pptxStream, options, cancel), options, cancel);

    /// <summary>Converts a PPTX stream to Markdown.</summary>
    public static string ConvertToMarkdown(Stream pptxStream, MarkdownExportOptions? options) =>
        ConvertToMarkdown(pptxStream, options, Cancel.None);

    /// <summary>
    /// Converts a PPTX file to a Markdown file, in UTF-8 with no byte order mark. The Markdown is
    /// written as the export goes rather than held as a string, so its length is limited only by
    /// <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>The file is deleted again if the conversion fails or is cancelled.</remarks>
    public static void ConvertToMarkdown(string pptxPath, string outputMarkdownPath, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        var document = Read(pptxPath, options, cancel);
        TextOutput.ToFile(outputMarkdownPath, _ => MarkdownExporter.Export(document, options, _, cancel));
    }

    /// <summary>
    /// Converts a PPTX stream to Markdown written to <paramref name="output"/>, in UTF-8 with no
    /// byte order mark. The Markdown is written as the export goes rather than held as a string, so
    /// its length is limited only by <see cref="MarkdownExportOptions.MaxOutputCharacters"/>.
    /// </summary>
    /// <remarks>
    /// Writing starts at the stream's position, and the stream is left open. If the conversion fails
    /// or is cancelled, what was written before it stopped stays in the stream.
    /// </remarks>
    public static void ConvertToMarkdown(Stream pptxStream, Stream output, MarkdownExportOptions? options = null, Cancel cancel = default)
    {
        var document = Read(pptxStream, options, cancel);
        TextOutput.ToStream(output, _ => MarkdownExporter.Export(document, options, _, cancel));
    }

    // The deck an HTML or Markdown export converts, parsed as its options say.
    static ParsedDocument Read(Stream pptxStream, ExportOptions? options, Cancel cancel) =>
        Parse(pptxStream, options?.DefaultFont, options?.Culture, cancel);

    static ParsedDocument Read(string pptxPath, ExportOptions? options, Cancel cancel)
    {
        using var stream = File.OpenRead(pptxPath);
        return Read(stream, options, cancel);
    }

    internal static ParsedDocument Parse(Stream pptxStream, string? defaultFont, CultureInfo? culture = null, Cancel cancel = default) =>
        new PresentationParser(defaultFont ?? DefaultFontSettings.DefaultFont, culture, cancel).Parse(pptxStream);

    /// <summary>
    /// Renders a parsed deck, invoking <paramref name="pageCallback"/> for each slide (the callback
    /// receives an action that writes the PNG data to a destination stream).
    /// </summary>
    /// <returns>Number of pages produced.</returns>
    private protected abstract int RenderPages(ParsedDocument document, ImageExportOptions options, Action<Action<Stream>> pageCallback);
}
