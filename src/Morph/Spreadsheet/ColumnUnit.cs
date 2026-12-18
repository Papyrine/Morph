using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Excel's column-width unit as it holds and prints a column: the workbook's body font's widest digit
/// in whole pixels of its 120-dpi screen and of its 600-dpi printer. Probed over COM and Excel's XPS
/// (2026-11-29, a 120-dpi screen, Microsoft Print to PDF at A4):
/// <list type="bullet">
/// <item>Each digit is the max digit's width at that device's whole ppem, its advance rounded or what
/// its hinting makes it (<see cref="ExcelDigits"/>): 9 and 47px under a Calibri 11 body, 10 and 50 under
/// Segoe UI 11, 10 and 51 under Century Gothic 11, 11 and 56 under Georgia 11, 9 and 46 under Arial
/// 10.</item>
/// <item>Excel holds a column in whole screen pixels, a stored width of <c>w</c> characters being
/// ECMA-376's <c>Truncate(((256w + Truncate(128 / digit)) / 256) × digit)</c> (<c>Columns.Width</c>
/// reads back that many 0.6pt pixels; 14.625 characters of Segoe UI 11 is 146px, 67.75 of Arial 11
/// 677). The 5px cell padding is ALREADY IN the stored width — §18.3.1.13 writes it
/// <c>(chars × digit + 5) / digit</c> — so adding 5 again double-counts it: fitted to printed gridlines
/// under six faces it measures −0.22 to +0.22px, i.e. zero.</item>
/// <item>It prints those pixels at <c>round(pixels ÷ screen digit × printer digit)</c> printer pixels,
/// then scales them by the zoom and rounds again: Calibri 11's 16, 21 and 25px columns print 84, 110 and
/// 131px, and simple-blue-timesheet-invoice's 146px column 730 (650 at its 89%).</item>
/// </list>
/// The unrounded advance (<c>SheetGridBuilder.MaxDigitWidth</c>) had run Segoe UI's printed columns 1.2%
/// narrow and Calibri's 1.1% wide; the rounding gives every unit fitted to printed gridlines before the
/// rule was known (7.519 for Calibri 11, 7.685 Corbel, 8.167 Consolas, in 96-dpi pixels).
/// </summary>
readonly record struct ColumnUnit(int ScreenPixels, int PrinterPixels)
{
    const int screenDpi = 120;
    const int printerDpi = 600;

    /// <summary>
    /// A stored width of <paramref name="characters"/> as printed at <paramref name="scale"/>, in points:
    /// the column's whole printer pixels at 100%, scaled and rounded to whole pixels again. Probed
    /// 2026-11-30 over COM and Excel's XPS, gridlines read as vectors: sixty columns under seven body
    /// fonts at fifteen zooms from 10 to 200% are this in all 6300 cases, where scaling alone is in 1533
    /// and rounding the columns' edges rather than their widths in 4914.
    /// </summary>
    public double Points(double characters, double scale = 1)
    {
        // in integers, so a half rounds up: the zoom is a whole percent
        var zoom = (long) Math.Round(scale * 100, MidpointRounding.AwayFromZero);
        var zoomed = (PrinterPixelsOf(characters) * zoom + 50) / 100;
        return zoomed * 72.0 / printerDpi;
    }

    /// <summary>A stored width of <paramref name="characters"/> in whole 600-dpi printer pixels, at 100%.</summary>
    public long PrinterPixelsOf(double characters)
    {
        if (characters <= 0)
        {
            return 0;
        }

        // ECMA-376 §18.3.1.13's pixels: Truncate(((256 × width + Truncate(128 / digit)) / 256) × digit),
        // which holds business-plan-checklist's 67.75 characters of Arial 11 at 677px, not 678
        var screen = Math.Truncate((256 * characters + Math.Truncate(128.0 / ScreenPixels)) / 256 * ScreenPixels);
        return (long) Math.Round(screen / ScreenPixels * PrinterPixels, MidpointRounding.AwayFromZero);
    }

    /// <summary>
    /// The printed widths, in points, of the range's columns from the sheet's <c>cols</c> runs. Each
    /// <c>col</c> covers an inclusive <c>min..max</c> span, and where two overlap the first declared
    /// wins; a hidden column is no width at all, and one no run covers (or that states no width) is the
    /// sheet's default. The runs are walked once, each over the columns it spans, rather than searched
    /// for every column.
    /// </summary>
    public double[] Widths(S.Worksheet worksheet, SheetRange range, double scale)
    {
        var count = range.ColumnCount;
        var covered = new bool[count];
        var characters = new double?[count];
        long first = range.FirstColumn;
        foreach (var run in worksheet.GetFirstChild<S.Columns>()?.Elements<S.Column>() ?? [])
        {
            if (run.Min?.Value is not { } min ||
                run.Max?.Value is not { } max)
            {
                continue;
            }

            var from = Math.Max(min, first) - first;
            var to = Math.Min(max, first + count - 1) - first;
            var width = run.Hidden?.Value == true ? 0 : run.Width?.Value;
            for (var i = from; i <= to; i++)
            {
                if (!covered[i])
                {
                    covered[i] = true;
                    characters[i] = width;
                }
            }
        }

        var fallback = DefaultCharacters(worksheet);
        var widths = new double[count];
        for (var i = 0; i < count; i++)
        {
            widths[i] = Points(characters[i] ?? fallback, scale);
        }

        return widths;
    }

    /// <summary>
    /// The stored width, in characters, of a column the sheet gives no width to: its
    /// <c>defaultColWidth</c>, or when it states none, the one Excel works out from
    /// <c>baseColWidth</c> (8 unless stated). That many digits and their padding, two sides of
    /// <c>ceil(digit / 4)</c> pixels and one for the gridline, are rounded up to a whole eight pixels.
    ///
    /// Probed 2026-11-30 over COM (a 120-dpi screen): under eighteen body fonts, with
    /// <c>baseColWidth</c> absent, 5, 8, 10, 12 and 20, all 126 columns are this many pixels, and
    /// Calibri 11's 80 print 418 printer pixels, 50.16pt. A fixed 8.43 characters, Excel's
    /// <c>StandardWidth</c> for Calibri 11 on a 96-dpi screen and not a stored width, printed them
    /// 47.64pt.
    /// </summary>
    public double DefaultCharacters(S.Worksheet worksheet)
    {
        var format = worksheet.SheetFormatProperties;
        if (format?.DefaultColumnWidth?.Value is { } stated)
        {
            return stated;
        }

        var characters = format?.BaseColumnWidth?.Value ?? 8;
        var padding = 2 * Math.Ceiling(ScreenPixels / 4.0) + 1;
        var pixels = Math.Ceiling((characters * ScreenPixels + padding) / 8) * 8;
        return pixels / ScreenPixels;
    }

    /// <summary>The unit of a body font: its widest digit in pixels at each device's whole ppem (<see cref="ExcelDigits"/>).</summary>
    public static ColumnUnit Of(Func<string, bool, bool, FontMetrics?> resolveFont, string family, double sizePoints)
    {
        // the max digit's advance in ems, from its 96-dpi width (which falls back to Calibri 11's)
        var ems = SheetGridBuilder.MaxDigitWidth(resolveFont, family, sizePoints) * 72 / 96 / sizePoints;
        return new(
            ExcelDigits.Screen(family, ems, Ppem(sizePoints, screenDpi)),
            ExcelDigits.Printer(family, ems, Ppem(sizePoints, printerDpi)));
    }

    static int Ppem(double sizePoints, int dpi) =>
        (int) Math.Round(sizePoints * dpi / 72, MidpointRounding.AwayFromZero);
}
