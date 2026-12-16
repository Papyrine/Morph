/// <summary>
/// Paints a document's pages as the layout finishes them (<c>Fragmenter.Pages</c>), each let go once it
/// is handed over, for the image exports: a long document is then never held whole, laid out or
/// painted. The pages are those an export of the whole layout draws (comments, the options' page
/// range), at the same resolution and in a render context of the same size, so the images are the
/// same images. The PDF export takes its pages from <see cref="Pages"/> too.
///
/// <para>That needs the resolution and the context's size settled before the first page comes, which
/// they are unless a page grows to its content (<see cref="PageSettings.FitHeightToContent"/>), or a
/// section's page is too large for <see cref="ImageExportOptions.MaxPagePixels"/> at the
/// <see cref="ImageExportOptions.Dpi"/> asked for, which lowers the resolution of every page to the
/// largest page's (<see cref="ImageExportOptions.EffectiveDpi"/>). Those are painted from the whole
/// layout (<see cref="Applies"/>).</para>
///
/// <para>Painted as they come, the pages are counted as they come: a Paint report carries no total
/// until the layout has found it (<see cref="ExportProgress"/>).</para>
/// </summary>
static class StreamedPages
{
    public static bool Applies(ParsedDocument document, ImageExportOptions options)
    {
        var sections = Fragmenter.Sections(document).ToList();
        return !sections.Any(_ => _.FitHeightToContent) &&
               options.EffectiveDpi(sections) == options.Dpi;
    }

    /// <summary>
    /// Lays the document out with <paramref name="measurer"/> and paints each page the options draw as
    /// it comes, at <see cref="ImageExportOptions.Dpi"/> in contexts made for the document's first
    /// section. Returns how many pages were painted.
    /// </summary>
    public static int Paint<TContext>(
        ParsedDocument document,
        ImageExportOptions options,
        CanonicalParagraphMeasurer measurer,
        Func<TContext> createContext,
        Action<TContext, LaidOutPage, Action<Action<Stream>>> paintPage,
        Action<Action<Stream>> pageCallback)
        where TContext : IDisposable
    {
        var cancel = options.Cancellation;
        var range = options.Pages;
        var painting = ProgressReports.Paint(options.OnProgress, null);
        var pages = Pages(document, measurer, range, options.OnProgress, painting, cancel)
            .Where(_ => range is not { } bounds || bounds.Contains(_.Number));
        if (options.ShowComments &&
            CommentMarkup.ForPages(document, measurer) is { } markup)
        {
            pages = pages.Select(markup);
        }

        if (options.MaxDegreeOfParallelism > 1)
        {
            return ParallelPages.PaintStream(pages, options.MaxDegreeOfParallelism, createContext, paintPage, pageCallback, cancel, painting);
        }

        using var context = createContext();
        var count = 0;
        foreach (var page in pages)
        {
            cancel.ThrowIfCancellationRequested();
            paintPage(context, page, pageCallback);
            painting?.Painted();
            count++;
        }

        return count;
    }

    /// <summary>
    /// The document's pages as the layout finishes them, up to the last <paramref name="range"/> draws,
    /// the pages before the range among them. Each is reported to <paramref name="onProgress"/> as it
    /// is laid out, and <paramref name="painting"/> is told how many pages the range draws once the
    /// layout knows: at the range's last page, or at the end of the document.
    /// </summary>
    public static IEnumerable<LaidOutPage> Pages(
        ParsedDocument document,
        CanonicalParagraphMeasurer measurer,
        PageRange? range,
        Action<ExportProgress>? onProgress,
        ProgressReports.Painting? painting,
        Cancel cancel)
    {
        var layout = ProgressReports.Layout(onProgress);
        Action<int>? onPage = null;
        Action<int>? onLaidOut = null;
        if (layout != null &&
            painting != null)
        {
            // Once the layout reaches the range's last page, every page the range draws is known.
            onPage = _ =>
            {
                layout(_);
                if (range is { } bounds &&
                    _ == bounds.End)
                {
                    painting.Total(Drawn(range, _));
                }
            };
            onLaidOut = _ => painting.Total(Drawn(range, _));
        }

        // The range's last page: where a header or footer reads the page count, Pages counts every page
        // first and lays them out again only as far as that.
        return new Fragmenter(measurer, document.Compatibility)
            .Pages(document, onPage, range?.End, onLaidOut, cancel);
    }

    // How many of a layout's first `pages` pages the range draws: all of them where there is none.
    static int Drawn(PageRange? range, int pages)
    {
        if (range is not { } bounds)
        {
            return pages;
        }

        return Math.Max(0, Math.Min(bounds.End, pages) - Math.Max(bounds.Start, 1) + 1);
    }
}
