using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// The page breaks put into a sheet by hand (<c>rowBreaks</c>, <c>colBreaks</c>), as the rows and columns
/// that start a page for one.
///
/// Probed over COM (Excel 16.0 build 20625, 2026-12-24), which lists a sheet's breaks without a printer:
/// a <c>brk</c> without <c>man</c> is where Excel itself last broke the page, and is worked out again; a
/// sheet fitted to a number of pages one way takes no break that way, but keeps those the other way
/// (<c>fitToHeight="0"</c> lists the row's and not the column's, <c>fitToWidth="0"</c> the column's and
/// not the row's, 1 by 1 and 2 by 2 neither); and one with a <c>min</c> and <c>max</c> is of those columns
/// (or rows), which Excel writes as those of the print area it was put into.
/// </summary>
static class ManualBreaks
{
    /// <summary>The rows of the range below its first that start a page.</summary>
    public static IReadOnlySet<int> Rows(S.Worksheet worksheet, SheetRange range) =>
        Fitted(worksheet, _ => _.FitToHeight?.Value)
            ? new HashSet<int>()
            : Starts(worksheet.GetFirstChild<S.RowBreaks>(), range.FirstRow, range.LastRow, range.FirstColumn - 1, range.LastColumn - 1);

    /// <summary>The columns of the range right of its first that start a page.</summary>
    public static IReadOnlySet<int> Columns(S.Worksheet worksheet, SheetRange range) =>
        Fitted(worksheet, _ => _.FitToWidth?.Value)
            ? new HashSet<int>()
            : Starts(worksheet.GetFirstChild<S.ColumnBreaks>(), range.FirstColumn, range.LastColumn, range.FirstRow - 1, range.LastRow - 1);

    static bool Fitted(S.Worksheet worksheet, Func<S.PageSetup, uint?> pages) =>
        worksheet.SheetProperties?.PageSetupProperties?.FitToPage?.Value == true &&
        (worksheet.GetFirstChild<S.PageSetup>() is { } setup ? pages(setup) ?? 1 : 1) > 0;

    // A break's id is the line it comes after, counted from one, and its min and max the lines it runs
    // over, counted from zero
    static HashSet<int> Starts(OpenXmlElement? breaks, int first, int last, int acrossFirst, int acrossLast)
    {
        HashSet<int> starts = [];
        foreach (var pageBreak in breaks?.Elements<S.Break>() ?? [])
        {
            if (pageBreak.ManualPageBreak?.Value == true &&
                pageBreak.Id?.Value is { } before &&
                before >= first &&
                before < last &&
                (pageBreak.Min?.Value ?? 0) <= acrossLast &&
                (pageBreak.Max?.Value ?? uint.MaxValue) >= acrossFirst)
            {
                starts.Add((int) before + 1);
            }
        }

        return starts;
    }
}
