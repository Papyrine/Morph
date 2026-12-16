namespace Morph;

/// <summary>
/// How far a paginated export has got, delivered to <see cref="PdfExportOptions.OnProgress"/> or
/// <see cref="ImageExportOptions.OnProgress"/> so a host can show "Page x of y" while a long document
/// converts.
/// </summary>
/// <param name="Stage">What the export is doing: laying the pages out, or drawing them.</param>
/// <param name="Page">
/// The pages finished so far in this stage. During <see cref="ExportStage.Layout"/> it counts the
/// pages laid out; during <see cref="ExportStage.Paint"/> the pages drawn, 1 to the pages the export
/// draws.
/// </param>
/// <param name="Total">
/// How many pages there will be, or <c>null</c> while it is not yet known: throughout
/// <see cref="ExportStage.Layout"/>, and during <see cref="ExportStage.Paint"/> until the layout has
/// found it, as an export draws each page as soon as it is laid out
/// (<see cref="PdfExportOptions.OnProgress"/>, <see cref="ImageExportOptions.OnProgress"/>). During
/// <see cref="ExportStage.Paint"/> it is the number of pages the export draws: every page, or only
/// those in the options' <c>Pages</c> range.
/// </param>
public sealed record ExportProgress(ExportStage Stage, int Page, int? Total);

/// <summary>The stages a paginated export reports through its options' <c>OnProgress</c>.</summary>
public enum ExportStage
{
    /// <summary>
    /// Breaking the document into pages. The page total is not known until this ends, so progress here
    /// carries no total.
    /// </summary>
    Layout,

    /// <summary>
    /// Drawing the laid-out pages, one at a time. Each page is drawn as soon as the layout has finished
    /// it, so these reports come between the layout's, with the total once the layout has found it. A
    /// document laid out whole first, as one whose footer reads the page count is, has every page drawn
    /// once the layout has ended, with the total known.
    /// </summary>
    Paint
}
