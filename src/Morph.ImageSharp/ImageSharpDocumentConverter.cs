namespace Morph;

/// <summary>
/// Converts DOCX documents to PNG images using SixLabors.ImageSharp.
/// </summary>
public sealed class ImageSharpDocumentConverter : DocumentConverter
{
    private protected override int RenderPages(ParsedDocument document, ImageExportOptions options, Action<Action<Stream>> pageCallback) =>
        RenderPagesCounted(document, options, pageCallback);

    // Paginate with the backend-independent Fragmenter and draw with ImageSharpPainter, each page as the
    // layout finishes it where it can be (StreamedPages), and otherwise once the whole document is laid
    // out (RenderLaidOut). The engine knows its own page total, so no NUMPAGES pre-count pass runs here;
    // the count is returned for the callers that need it. Internal so tests can drive it with a
    // synthesized ParsedDocument.
    internal static int RenderPagesCounted(ParsedDocument document, ImageExportOptions options, Action<Action<Stream>> pageCallback)
    {
        if (!StreamedPages.Applies(document, options))
        {
            return RenderLaidOut(document, options, pageCallback);
        }

        using var fontResolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        var measurer = new CanonicalParagraphMeasurer(LayoutFonts.ToDelegate(fontResolver), options.FontWidthScale, document.Compatibility, LayoutFonts.Covers(fontResolver));
        return StreamedPages.Paint(
            document,
            options,
            measurer,
            () => CreateContext(document, options),
            (context, page, callback) => ImageSharpPainter.PaintPage(page, context, options.Crop, callback),
            pageCallback);
    }

    // The document laid out whole, then painted: for pages whose size or resolution only the whole
    // layout settles (StreamedPages.Applies), and for the tests that hold the streamed pages to these.
    internal static int RenderLaidOut(ParsedDocument document, ImageExportOptions options, Action<Action<Stream>> pageCallback)
    {
        var laidOut = Layout(document, options);
        var cancel = options.Cancellation;
        cancel.ThrowIfCancellationRequested();

        var progress = ProgressReports.Paint(options.OnProgress, laidOut.Pages.Count);
        var parallelism = Math.Min(options.MaxDegreeOfParallelism, laidOut.Pages.Count);
        if (parallelism > 1)
        {
            ParallelPages.Paint(laidOut.Pages, parallelism, () => PaintingContext(document, laidOut, options), (context, page, callback) => ImageSharpPainter.PaintPage(page, context, options.Crop, callback), pageCallback, cancel, progress);
            return laidOut.Pages.Count;
        }

        using var context = PaintingContext(document, laidOut, options);
        foreach (var page in laidOut.Pages)
        {
            cancel.ThrowIfCancellationRequested();
            ImageSharpPainter.PaintPage(page, context, options.Crop, pageCallback);
            progress?.Painted();
        }

        return laidOut.Pages.Count;
    }

    /// <summary>
    /// <see cref="RenderPagesCounted"/>, a page at a time: lays the document out now and paints each page
    /// only when <see cref="PageRun.Paint"/> asks for it, so a caller on the browser's one thread can hand
    /// it back between pages. The pages are the bytes <see cref="RenderPagesCounted"/> writes.
    /// </summary>
    internal static PageRun StartPages(ParsedDocument document, ImageExportOptions options)
    {
        var laidOut = Layout(document, options);
        return new(laidOut, PaintingContext(document, laidOut, options), options.Crop);
    }

    internal sealed class PageRun(LaidOutDocument laidOut, ImageSharpRenderContext context, PageCrop crop) : IDisposable
    {
        public int Count => laidOut.Pages.Count;

        public byte[] Paint(int index) =>
            PageSink.ToMemory(_ => ImageSharpPainter.PaintPage(laidOut.Pages[index], context, crop, _))[0];

        public void Dispose() =>
            context.Dispose();
    }

    // A page too large for the pixel budget paints at the highest resolution that fits it
    // (ImageExportOptions.MaxPagePixels).
    static ImageSharpRenderContext PaintingContext(ParsedDocument document, LaidOutDocument laidOut, ImageExportOptions options)
    {
        var painting = options with
        {
            Dpi = options.EffectiveDpi(laidOut.Pages.Select(_ => _.Settings))
        };
        return CreateContext(document, painting, laidOut.ContextSettings(document.PageSettings));
    }

    // The two halves of RenderPagesCounted, split so a caller that paints pages on demand (the Blazor
    // viewer: lay out once, paint whichever page scrolls into view at whatever resolution the zoom asks
    // for) runs the one canonical layout recipe rather than a copy of it. Layout is DPI-independent —
    // the tree is in points — so the same LaidOutDocument serves every context CreateContext makes.
    internal static LaidOutDocument Layout(ParsedDocument document, ImageExportOptions options)
    {
        // A cancel is heard between the steps, as Fragmenter.Layout hears it.
        LaidOutDocument? laidOut = null;
        foreach (var step in LayoutSteps(document, options))
        {
            options.Cancellation.ThrowIfCancellationRequested();
            laidOut = step;
        }

        return laidOut!;
    }

    // Layout as steps, for the viewer, which shares its thread with the browser: null wherever the work can
    // be left a while, and the document last (Fragmenter.Steps).
    internal static IEnumerable<LaidOutDocument?> LayoutSteps(ParsedDocument document, ImageExportOptions options)
    {
        using var fontResolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        var measurer = new CanonicalParagraphMeasurer(LayoutFonts.ToDelegate(fontResolver), options.FontWidthScale, document.Compatibility, LayoutFonts.Covers(fontResolver));
        foreach (var step in LayoutSteps(document, options, measurer))
        {
            yield return step;
        }
    }

    // The same with a measurer of the caller's, which may know the document's paragraphs from laying an
    // earlier parse of it out (MeasureMemory).
    internal static IEnumerable<LaidOutDocument?> LayoutSteps(ParsedDocument document, ImageExportOptions options, CanonicalParagraphMeasurer measurer)
    {
        var steps = new Fragmenter(measurer, document.Compatibility).Steps(
            document.Elements,
            document.PageSettings,
            document.Header,
            document.Footer,
            document.FirstPageHeader,
            document.FirstPageFooter,
            document.EvenPageHeader,
            document.EvenPageFooter,
            DocumentNotes.From(document),
            document.Bookmarks,
            ProgressReports.Layout(options.OnProgress),
            Fragmenter.LastPageDrawn(document, options.Pages));
        foreach (var step in steps)
        {
            yield return step?
                .WithComments(document, measurer, options.ShowComments)
                .FitToContent(options.Dpi)
                .Restrict(options.Pages);
        }
    }

    internal static ImageSharpRenderContext CreateContext(ParsedDocument document, ImageExportOptions options) =>
        CreateContext(document, options, document.PageSettings);

    static ImageSharpRenderContext CreateContext(ParsedDocument document, ImageExportOptions options, PageSettings page) =>
        new(page, options.Dpi, document.Compatibility, options.FontWidthScale, options.FontFallback, options.FontDirectory, options.DeterministicRendering);
}
