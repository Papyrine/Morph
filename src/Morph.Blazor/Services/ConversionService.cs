namespace Morph;

/// <summary>
/// Wraps Morph's converters for the browser: an Office file arrives as an in-memory <c>byte[]</c> (a WASM
/// client has no filesystem) and every output is produced as bytes ready to download. Three inputs are
/// read — Word <c>.docx</c>, Excel <c>.xlsx</c> and PowerPoint <c>.pptx</c> — and each converts to every
/// <see cref="OutputFormat"/>, so the source only picks which of Morph's converter families to route
/// through. Rendering uses the <see cref="ImageSharpDocumentConverter"/> family because it is pure-managed
/// and runs in WebAssembly; the Skia backend would need a native wasm build that the NuGet assets don't
/// ship. PDF is written by a package of its own, Morph.Blazor.Pdf, since what writes it is native (see
/// <see cref="ToPdf"/>). The rendered formats (PNG, PDF) resolve fonts against a directory of bundled Aptos faces
/// (<see cref="FontStore"/>) with every other family mapped onto Aptos — so any file renders, its own
/// fonts substituted rather than failing. The text formats (HTML, Markdown, plain text) draw nothing
/// but still take the directory, because a workbook's column widths are measured off its body font —
/// see <see cref="ToHtml"/>.
/// </summary>
public static class ConversionService
{
    static IReadOnlyList<FormatInfo> AllFormats { get; } =
    [
        new(OutputFormat.Png, "PNG image", ".png", "image/png"),
        new(OutputFormat.Pdf, "PDF", ".pdf", "application/pdf"),
        new(OutputFormat.Html, "HTML", ".html", "text/html"),
        new(OutputFormat.Markdown, "Markdown", ".md", "text/markdown"),
        new(OutputFormat.Text, "Plain text", ".txt", "text/plain"),
    ];

    static IReadOnlyList<FormatInfo> FormatsWithoutPdf { get; } =
        AllFormats.Where(_ => _.Format != OutputFormat.Pdf).ToList();

    // For the whole process rather than a service of one container: whether an app can write PDFs is
    // decided by what is linked into its .wasm, and this class is static throughout.
    static PdfWriter? pdfWriter;

    /// <summary>
    /// Everything a source file can be converted into. <see cref="OutputFormat.Pdf"/> is one of them only
    /// in an app that references the Morph.Blazor.Pdf package and has called its <c>AddMorphPdf()</c>.
    /// </summary>
    public static IReadOnlyList<FormatInfo> WritableFormats
    {
        get
        {
            if (pdfWriter is null)
            {
                return FormatsWithoutPdf;
            }

            return AllFormats;
        }
    }

    // What Morph.Blazor.Pdf's AddMorphPdf calls.
    internal static void WritePdfWith(PdfWriter writer) =>
        pdfWriter = writer;

    /// <summary>The Office formats that can be read, in the order the upload panel offers them.</summary>
    public static IReadOnlyList<InputFormatInfo> ReadableFormats { get; } =
    [
        new(InputFormat.Docx, "Word document", ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "Word", "page")
        {
            Icon = Lucide.FileText
        },
        new(InputFormat.Xlsx, "Excel workbook", ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Excel", "page")
        {
            Icon = Lucide.FileSpreadsheet
        },
        new(InputFormat.Pptx, "PowerPoint presentation", ".pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation", "PowerPoint", "slide")
        {
            Icon = Lucide.Presentation
        },
    ];

    /// <summary>The <c>accept</c> list for the file input — every readable extension.</summary>
    public static string ReadableAccept { get; } =
        string.Join(',', ReadableFormats.Select(_ => _.Extension));

    /// <summary>
    /// Looks up the <see cref="FormatInfo"/> for an output format, PDF's whether or not the app can write
    /// one (see <see cref="WritableFormats"/>).
    /// </summary>
    public static FormatInfo? Find(OutputFormat format) =>
        AllFormats.FirstOrDefault(_ => _.Format == format);

    /// <summary>
    /// Looks up the <see cref="InputFormatInfo"/> for an input format. Non-null (unlike the
    /// <see cref="OutputFormat"/> overload): every member of the enum has a row, and a new one added
    /// without one should fail loudly rather than render a blank label.
    /// </summary>
    public static InputFormatInfo Find(InputFormat format) =>
        ReadableFormats.First(_ => _.Format == format);

    /// <summary>
    /// Identifies an uploaded file by extension, or null when it isn't one Morph reads. Extension is
    /// the only signal available — the browser's reported MIME type varies by OS and is often empty.
    /// </summary>
    public static InputFormatInfo? Detect(string fileName) =>
        ReadableFormats.FirstOrDefault(_ => fileName.EndsWith(_.Extension, StringComparison.OrdinalIgnoreCase));

    /// <summary>True when the uploaded file name looks like something Morph can read.</summary>
    public static bool CanRead(string fileName) =>
        Detect(fileName) is not null;

    // Any font the source names that the bundled Aptos faces don't cover is mapped to Aptos, so a file
    // using Calibri, Times New Roman, "Aptos Light", etc. still renders (substituted, not failed). The
    // text exports set it as well, so a workbook's grid is measured off the face the renderers draw.
    const string fallbackFont = "Aptos";

    /// <summary>
    /// Renders every page of the source to a PNG — one <c>byte[]</c> per page (per slide, for a deck).
    /// Drives both the on-screen preview and the PNG download. <paramref name="fontDirectory"/> pins font
    /// resolution to the bundled Aptos faces (see <see cref="FontStore"/>): without it the renderer walks
    /// its OS-font fallback chain and throws in the browser / on a clean CI runner.
    /// </summary>
    public static IReadOnlyList<byte[]> RenderPngPages(byte[] bytes, InputFormat source, ImageSettings settings, string fontDirectory, Cancel cancel = default)
    {
        using var stream = new MemoryStream(bytes);
        var options = ImageOptions(settings.Dpi, fontDirectory, settings.Crop);
        return source switch
        {
            InputFormat.Docx => new ImageSharpDocumentConverter().ConvertToImageData(stream, options, cancel),
            InputFormat.Xlsx => new ImageSharpExcelConverter().ConvertToImageData(stream, options, cancel),
            InputFormat.Pptx => new ImageSharpPowerPointConverter().ConvertToImageData(stream, options, cancel),
            _ => throw UnknownSource(source),
        };
    }

    // RenderPngPages a page at a time, for a caller that hands the thread back between pages: parsed as
    // the converters parse and painted by the converters' own recipe, so the pages are the same bytes.
    // The cancel stops the parse, and the layout as the converters' layout stops.
    internal static ImageSharpDocumentConverter.PageRun StartPngPages(byte[] bytes, InputFormat source, ImageSettings settings, string fontDirectory, Cancel cancel = default)
    {
        using var stream = new MemoryStream(bytes);
        var options = ImageOptions(settings.Dpi, fontDirectory, settings.Crop) with
        {
            Cancellation = cancel
        };
        DefaultFontSettings.MarkRenderOccurred();
        var document = source switch
        {
            InputFormat.Docx => DocumentConverter.Parse(stream, options.DefaultFont, options.UseLetterPageSize, culture: options.Culture, cancel: cancel),
            InputFormat.Xlsx => ExcelConverter.Parse(stream, options, cancel),
            InputFormat.Pptx => PowerPointConverter.Parse(stream, options.DefaultFont, options.Culture, cancel),
            _ => throw UnknownSource(source),
        };
        return ImageSharpDocumentConverter.StartPages(document, options);
    }

    /// <summary>
    /// Renders every page of the source for display: the PNG at <paramref name="dpi"/>, the page size, and
    /// the page's selectable text (<see cref="RenderedPage.TextLayer"/>). The source is parsed and laid out
    /// once for all of it. Always the whole sheet — a text layer cannot line up with a cropped image — so
    /// <see cref="RenderPngPages"/> remains the call for a cropped download.
    /// </summary>
    public static IReadOnlyList<RenderedPage> RenderPages(byte[] bytes, InputFormat source, int dpi, string fontDirectory, Cancel cancel = default)
    {
        cancel.ThrowIfCancellationRequested();
        using var document = PagedDocument.Open(bytes, source, fontDirectory, cancel: cancel);
        var pages = new List<RenderedPage>(document.PageCount);
        for (var index = 0; index < document.PageCount; index++)
        {
            cancel.ThrowIfCancellationRequested();
            pages.Add(new(document.RenderPage(index, dpi), document.WidthPoints(index), document.HeightPoints(index), document.TextLayer(index)));
        }

        return pages;
    }

    // The raster options every render in this package shares — the PNG download, the preview and the
    // viewer — so they resolve fonts identically and a page renders the same whichever path drew it.
    internal static ImageExportOptions ImageOptions(int dpi, string fontDirectory, PageCrop crop = PageCrop.FullPage) =>
        new()
        {
            Dpi = dpi,
            Crop = crop,
            FontDirectory = fontDirectory,
            FontFallback = _ => fallbackFont,
        };

    /// <summary>
    /// Exports the source as Markdown. <paramref name="fontDirectory"/> pins font resolution for the
    /// same reason the HTML export needs it — see <see cref="ToHtml"/>. <paramref name="cancel"/> stops the
    /// parse and the writing.
    /// </summary>
    public static string ToMarkdown(byte[] bytes, InputFormat source, string fontDirectory, Cancel cancel = default)
    {
        using var stream = new MemoryStream(bytes);
        MarkdownExportOptions options = new()
        {
            FontDirectory = fontDirectory,
            FontFallback = _ => fallbackFont,
        };
        return source switch
        {
            InputFormat.Docx => DocumentConverter.ConvertToMarkdown(stream, options, cancel),
            InputFormat.Xlsx => ExcelConverter.ConvertToMarkdown(stream, options, cancel),
            InputFormat.Pptx => PowerPointConverter.ConvertToMarkdown(stream, options, cancel),
            _ => throw UnknownSource(source),
        };
    }

    /// <summary>
    /// Exports the source as a self-contained HTML document — the exporter's defaults emit the full
    /// document wrapper with styles inline and images embedded as data URIs, so the single file views
    /// anywhere with no companion assets.
    ///
    /// <paramref name="fontDirectory"/> pins font resolution even though nothing is drawn: Excel's
    /// column-width unit is the widest digit of the workbook's body font, so a sheet's <c>td</c> widths
    /// are whatever face resolves. Left to the OS they differ per machine — the sample invoice's Arial
    /// resolves on Windows and falls through to the bundled Aptos on a clean Linux runner, moving every
    /// column by 4%.
    ///
    /// <paramref name="cancel"/> stops the parse and the writing.
    /// </summary>
    public static string ToHtml(byte[] bytes, InputFormat source, string fontDirectory, Cancel cancel = default) =>
        ExportHtml(
            bytes,
            source,
            new()
            {
                FontDirectory = fontDirectory,
                FontFallback = _ => fallbackFont,
            },
            cancel);

    /// <summary>
    /// Exports the source as plain text: what the HTML export reads as, written straight from the
    /// parsed document (<see cref="TextExporter"/>). <paramref name="cancel"/> stops the parse; the
    /// writing is quick, so it is not checked there.
    /// </summary>
    public static string ToText(byte[] bytes, InputFormat source, string fontDirectory, Cancel cancel = default)
    {
        TextExportOptions options = new()
        {
            FontDirectory = fontDirectory,
            FontFallback = _ => fallbackFont,
        };
        using var stream = new MemoryStream(bytes);
        var document = source switch
        {
            InputFormat.Docx => DocumentConverter.Parse(stream, options.DefaultFont, options.UseLetterPageSize, culture: options.Culture, cancel: cancel),
            InputFormat.Xlsx => ExcelConverter.Parse(stream, options, cancel),
            InputFormat.Pptx => PowerPointConverter.Parse(stream, options.DefaultFont, options.Culture, cancel),
            _ => throw UnknownSource(source),
        };
        return TextExporter.Export(document, options);
    }

    static string ExportHtml(byte[] bytes, InputFormat source, HtmlExportOptions options, Cancel cancel)
    {
        using var stream = new MemoryStream(bytes);
        return source switch
        {
            InputFormat.Docx => DocumentConverter.ConvertToHtml(stream, options, cancel),
            InputFormat.Xlsx => ExcelConverter.ConvertToHtml(stream, options, cancel),
            InputFormat.Pptx => PowerPointConverter.ConvertToHtml(stream, options, cancel),
            _ => throw UnknownSource(source),
        };
    }

    /// <summary>
    /// Exports the source as a vector-text PDF. <paramref name="fontDirectory"/> supplies the fonts to
    /// the PDF backend — in the browser this is the in-memory directory <see cref="FontStore"/> populates.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The app has not added PDF: the Morph.Blazor.Pdf package writes it, once its <c>AddMorphPdf()</c> has
    /// been called.
    /// </exception>
    public static byte[] ToPdf(byte[] bytes, InputFormat source, string fontDirectory, Cancel cancel = default)
    {
        if (pdfWriter is not { } write)
        {
            throw new InvalidOperationException("PDF output is the Morph.Blazor.Pdf package's: reference it, and call builder.Services.AddMorphPdf() at startup.");
        }

        using var stream = new MemoryStream(bytes);
        PdfExportOptions options = new()
        {
            FontDirectory = fontDirectory,
            FontFallback = _ => fallbackFont,
        };
        return write(stream, source, options, cancel);
    }

    /// <summary>
    /// Produces the downloadable payload for the chosen <paramref name="format"/>. PNG is a single
    /// <c>.png</c> for a one-page source, or a <c>.zip</c> of <c>page_0001.png</c>… when it has several —
    /// the extension and content type therefore travel with the bytes rather than being read off
    /// <see cref="FormatInfo"/>, which can't know the page count up front. <paramref name="fontDirectory"/>
    /// pins font resolution for every format — the text ones draw nothing, but a workbook's column widths
    /// are measured off its body font (see <see cref="ToHtml"/>). <paramref name="cancel"/> stops the
    /// parse, and the PNG and PDF renders between pages.
    /// </summary>
    public static DownloadPayload BuildDownload(byte[] bytes, InputFormat source, OutputFormat format, ImageSettings image, string fontDirectory, Cancel cancel = default)
    {
        cancel.ThrowIfCancellationRequested();
        var utf8 = Encoding.UTF8;
        return format switch
        {
            OutputFormat.Png => PngDownload(RenderPngPages(bytes, source, image, fontDirectory, cancel)),
            OutputFormat.Pdf => new(ToPdf(bytes, source, fontDirectory, cancel), ".pdf", "application/pdf"),
            OutputFormat.Html => new(utf8.GetBytes(ToHtml(bytes, source, fontDirectory, cancel)), ".html", "text/html"),
            OutputFormat.Markdown => new(utf8.GetBytes(ToMarkdown(bytes, source, fontDirectory, cancel)), ".md", "text/markdown"),
            OutputFormat.Text => new(utf8.GetBytes(ToText(bytes, source, fontDirectory, cancel)), ".txt", "text/plain"),
            _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Unknown output format."),
        };
    }

    internal static ArgumentOutOfRangeException UnknownSource(InputFormat source) =>
        new(nameof(source), source, "Unknown input format.");

    internal static DownloadPayload PngDownload(IReadOnlyList<byte[]> pages)
    {
        if (pages.Count == 1)
        {
            return new(pages[0], ".png", "image/png");
        }

        return new(ZipPages(pages), ".zip", "application/zip");
    }

    static byte[] ZipPages(IReadOnlyList<byte[]> pages)
    {
        using var memory = new MemoryStream();
        using (var archive = new ZipArchive(memory, ZipArchiveMode.Create, leaveOpen: true))
        {
            for (var i = 0; i < pages.Count; i++)
            {
                var entry = archive.CreateEntry($"page_{i + 1:D4}.png", CompressionLevel.Optimal);
                using var entryStream = entry.Open();
                entryStream.Write(pages[i], 0, pages[i].Length);
            }
        }

        return memory.ToArray();
    }
}

/// <summary>A downloadable conversion result: the bytes plus the file extension and MIME type to serve them with.</summary>
public sealed record DownloadPayload(byte[] Bytes, string Extension, string ContentType);
