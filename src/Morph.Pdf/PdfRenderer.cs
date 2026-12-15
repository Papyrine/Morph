/// <summary>
/// Renders a parsed document to PDF through Krilla: to a byte array, a stream or a file. Shared entry
/// point for the DOCX → PDF and HTML → PDF public converters. Krilla writes the same bytes for the same
/// input — no timestamp, no random identifier, deterministic font subset tags — so the output can be
/// snapshot-tested as it comes.
/// </summary>
static class PdfRenderer
{
    public static byte[] Render(ParsedDocument document, PdfExportOptions? optionsOrNull, Cancel cancel = default)
    {
        byte[] pdf = [];
        Render(document, optionsOrNull, cancel, _ => pdf = _.Finish());
        return pdf;
    }

    /// <summary>
    /// Writes the PDF to <paramref name="output"/> straight from Krilla's native buffer, so a large PDF
    /// is not also copied into a managed array, nor limited to what one holds.
    /// </summary>
    public static void Render(ParsedDocument document, PdfExportOptions? optionsOrNull, Stream output, Cancel cancel = default) =>
        Render(document, optionsOrNull, cancel, _ => _.Finish(output));

    /// <summary>
    /// Writes the PDF to a file as <see cref="Render(ParsedDocument, PdfExportOptions?, Stream, Cancel)"/>
    /// writes a stream. The file is created once the PDF has serialized, so a conversion that fails or is
    /// cancelled leaves none.
    /// </summary>
    public static void Render(ParsedDocument document, PdfExportOptions? optionsOrNull, string path, Cancel cancel = default) =>
        Render(document, optionsOrNull, cancel, _ => _.Save(path));

    // Paginate with the backend-independent Fragmenter and draw with PdfPainter
    // (docs/layout-engine.md). The engine knows its own page total
    // (LaidOutDocument.Pages.Count), so no NUMPAGES pre-count pass runs here (the deleted
    // CountPagesIfRequired laid the whole document out a second time); PAGE restarts and SECTIONPAGES resolve
    // per section inside the engine (Fragmenter.PageNumbers).
    static void Render(ParsedDocument document, PdfExportOptions? optionsOrNull, Cancel cancel, Action<KrillaDocument> finish)
    {
        cancel.ThrowIfCancellationRequested();
        var options = optionsOrNull ?? new PdfExportOptions();
        using var fontResolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        var measurer = new CanonicalParagraphMeasurer(LayoutFonts.ToDelegate(fontResolver), options.FontWidthScale, document.Compatibility, LayoutFonts.Covers(fontResolver));
        var laidOut = new Fragmenter(measurer, document.Compatibility)
            .Layout(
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
                Fragmenter.LastPageDrawn(document, options.Pages),
                cancel)
            .WithComments(document, measurer, options.ShowComments);
        cancel.ThrowIfCancellationRequested();

        // The painter's context resolves fonts with the conversion's own width scale, fallback and
        // compatibility settings — the same values LayoutFonts gave the measurer above. They have to agree:
        // the measurer decides where a line breaks, the painter draws it, and a painter resolving a different
        // face would put text off its measured line.
        // A page range draws only the pages in it; the page numbers in the PDF run 1..N over them.
        using var context = PdfPainter.NewContext(laidOut, document.Compatibility, options.FontWidthScale, options.FontFallback, options.FontDirectory);
        PdfPainter.Paint(laidOut, context, options.RasterizeWordArt, options.OnWarning, options.Pages, cancel, options.OnProgress);
        finish(context.Document);
    }
}
