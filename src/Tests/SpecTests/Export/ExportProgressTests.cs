/// <summary>
/// <see cref="PdfExportOptions.OnProgress"/> and <see cref="ImageExportOptions.OnProgress"/> tell a host
/// how far an export has got: each page as layout finishes it, with no total yet, and each page as it
/// is drawn, as page x of the total once the layout has found it. Each page is drawn as it comes
/// (StreamedPages), unless the document is laid out whole first. Reports are compared as text — <c>L3</c>
/// for page 3 laid out, <c>P3/18</c> for page 3 of 18 drawn, <c>P3/?</c> for page 3 drawn before the
/// total is known — so a failure shows the whole sequence.
/// </summary>
public class ExportProgressTests
{
    static string fonts = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    // Eighteen pages, none of which has to wait for a later one to be drawn.
    const string streamed = "word/page_vertical_alignment/input.docx";

    // Seven pages of one section, each ended by the paragraph that does not fit on it.
    const string flowing = "word/complex_spacing/input.docx";

    static string Input(string path) =>
        ProjectFiles.ProjectDirectory + "Inputs" + path;

    static PdfExportOptions Options(List<ExportProgress> reports, PageRange? pages = null) =>
        new()
        {
            FontDirectory = fonts,
            UseLetterPageSize = false,
            Pages = pages,
            OnProgress = reports.Add
        };

    // A low resolution keeps the image tests quick: progress does not depend on it.
    static ImageExportOptions ImageOptions(List<ExportProgress> reports, PageRange? pages = null, int parallelism = 1) =>
        new()
        {
            FontDirectory = fonts,
            UseLetterPageSize = false,
            Dpi = 20,
            Pages = pages,
            MaxDegreeOfParallelism = parallelism,
            OnProgress = reports.Add
        };

    [Test]
    public async Task Skia_word_images_report_each_page_painted_as_it_is_laid_out()
    {
        var reports = new List<ExportProgress>();

        new SkiaDocumentConverter().ConvertToImageData(Input(streamed), ImageOptions(reports));

        await Assert.That(Text(reports)).IsEqualTo(Streamed(18));
    }

    [Test]
    public async Task ImageSharp_word_images_report_each_page_painted_as_it_is_laid_out()
    {
        var reports = new List<ExportProgress>();

        new ImageSharpDocumentConverter().ConvertToImageData(Input(streamed), ImageOptions(reports));

        await Assert.That(Text(reports)).IsEqualTo(Streamed(18));
    }

    // The workbook's footer reads "Page &P of &N", which only the whole layout knows, so every page is
    // laid out before the first is painted.
    [Test]
    public async Task Excel_images_report_each_page_laid_out_then_painted()
    {
        var reports = new List<ExportProgress>();

        new SkiaExcelConverter().ConvertToImageData(Input("excel/personal-budget/input.xlsx"), ImageOptions(reports));

        await Assert.That(Text(reports)).IsEqualTo(Expected(4));
    }

    [Test]
    public async Task PowerPoint_images_report_each_slide_painted_as_it_is_laid_out()
    {
        var reports = new List<ExportProgress>();

        new ImageSharpPowerPointConverter().ConvertToImageData(Input("powerpoint/pebble/input.pptx"), ImageOptions(reports));

        await Assert.That(Text(reports)).IsEqualTo(Streamed(12));
    }

    // Painted on several threads, pages are taken a batch at a time, eight for each thread, and the
    // batch painted once it is whole: two threads take sixteen of the eighteen pages before the total
    // is known, and the last two after.
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task Parallel_painting_paints_a_batch_at_a_time(bool skia)
    {
        var reports = new List<ExportProgress>();
        var options = ImageOptions(reports, parallelism: 2);
        var input = Input(streamed);

        if (skia)
        {
            new SkiaDocumentConverter().ConvertToImageData(input, options);
        }
        else
        {
            new ImageSharpDocumentConverter().ConvertToImageData(input, options);
        }

        var layout = Enumerable.Range(1, 16).Select(_ => $"L{_}");
        var batch = Enumerable.Range(1, 16).Select(_ => $"P{_}/?");
        await Assert.That(Text(reports)).IsEqualTo(string.Join(' ', [.. layout, .. batch, "L17 L18 P17/18 P18/18"]));
    }

    // Pages finish in no fixed order across threads, but the count is taken under one lock, so the
    // host still sees 1..N, one call at a time. Four threads take all eighteen pages as one batch.
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task Parallel_painting_still_counts_up_one_page_at_a_time(bool skia)
    {
        var reports = new List<ExportProgress>();
        var inside = 0;
        var overlapped = false;
        var options = ImageOptions(reports, parallelism: 4) with
        {
            OnProgress = _ =>
            {
                if (Interlocked.Increment(ref inside) > 1)
                {
                    overlapped = true;
                }

                reports.Add(_);
                Thread.Sleep(1);
                Interlocked.Decrement(ref inside);
            }
        };
        var input = Input(streamed);

        if (skia)
        {
            new SkiaDocumentConverter().ConvertToImageData(input, options);
        }
        else
        {
            new ImageSharpDocumentConverter().ConvertToImageData(input, options);
        }

        await Assert.That(overlapped).IsFalse();
        await Assert.That(Text(reports)).IsEqualTo(Expected(18));
    }

    // Layout stops once the range's last page is finished, which here is with the paragraph that did not fit on
    // it already on the page after, so that page is reported too and is the last of the seven. Paint counts only
    // the pages the range draws, which are all known once the layout reaches the last of them.
    [Test]
    public async Task An_image_page_range_paints_only_its_own_pages()
    {
        var reports = new List<ExportProgress>();

        new SkiaDocumentConverter().ConvertToImageData(Input(flowing), ImageOptions(reports, new(3, 5)));

        await Assert.That(Text(reports)).IsEqualTo("L1 L2 L3 P1/? L4 P2/? L5 P3/3 L6");
    }

    static string Text(IEnumerable<ExportProgress> reports) =>
        string.Join(' ', reports.Select(Text));

    static string Text(ExportProgress report)
    {
        if (report.Stage == ExportStage.Layout)
        {
            return $"L{report.Page}{(report.Total == null ? "" : "/" + report.Total)}";
        }

        return $"P{report.Page}/{report.Total?.ToString() ?? "?"}";
    }

    // Layout 1..pages with no total, then paint 1..pages of pages.
    static string Expected(int pages) =>
        Text(
        [
            .. Enumerable.Range(1, pages).Select(_ => new ExportProgress(ExportStage.Layout, _, null)),
            .. Enumerable.Range(1, pages).Select(_ => new ExportProgress(ExportStage.Paint, _, pages))
        ]);

    // Each page painted once it is laid out, which in these documents is before the next is: with no
    // total until the layout ends, which it does as it finishes the last page.
    static string Streamed(int pages) =>
        Text(
            Enumerable.Range(1, pages)
                .SelectMany(_ => new ExportProgress[]
                {
                    new(ExportStage.Layout, _, null),
                    new(ExportStage.Paint, _, _ == pages ? pages : null)
                }));

    [Test]
    public async Task Word_reports_each_page_drawn_as_it_is_laid_out()
    {
        var reports = new List<ExportProgress>();

        PdfDocumentConverter.ConvertToPdf(Input(streamed), Options(reports));

        await Assert.That(Text(reports)).IsEqualTo(Streamed(18));
    }

    // The contents page reads the pages its headings are on (PAGEREF, in a link to each), so every page is laid
    // out before the first is drawn.
    [Test]
    public async Task Word_reports_a_document_with_a_contents_page_laid_out_then_drawn()
    {
        var reports = new List<ExportProgress>();

        PdfDocumentConverter.ConvertToPdf(Input("word/business-plans/12/input.docx"), Options(reports));

        await Assert.That(Text(reports)).IsEqualTo(Expected(18));
    }

    // The workbook's footer reads "Page &P of &N", which only the whole layout knows, so every page is
    // laid out before the first is drawn.
    [Test]
    public async Task Excel_reports_each_page_laid_out_then_drawn()
    {
        var reports = new List<ExportProgress>();

        PdfExcelConverter.ConvertToPdf(Input("excel/personal-budget/input.xlsx"), Options(reports));

        // Four pages whole; the scenario snapshots stop at two (ScenarioInputs.Pages).
        await Assert.That(Text(reports)).IsEqualTo(Expected(4));
    }

    [Test]
    public async Task PowerPoint_reports_each_slide_drawn_as_it_is_laid_out()
    {
        var reports = new List<ExportProgress>();

        PdfPowerPointConverter.ConvertToPdf(Input("powerpoint/pebble/input.pptx"), Options(reports));

        // Twelve slides whole; the scenario snapshots stop at two (ScenarioInputs.Pages).
        await Assert.That(Text(reports)).IsEqualTo(Streamed(12));
    }

    [Test]
    public async Task A_parsed_document_reports_through_its_export()
    {
        var reports = new List<ExportProgress>();
        var document = new WordDocument(Input(streamed));

        document.ExportToPdf(Options(reports));

        await Assert.That(Text(reports)).IsEqualTo(Streamed(18));
    }

    // Layout stops once the range's last page is finished, which here is with the paragraph that did not fit on
    // it already on the page after, so that page is reported too and is the last of the seven. Paint counts only
    // the pages the range draws, which are all known once the layout reaches the last of them.
    [Test]
    public async Task A_page_range_paints_only_its_own_pages()
    {
        var reports = new List<ExportProgress>();

        PdfDocumentConverter.ConvertToPdf(Input(flowing), Options(reports, new(3, 5)));

        await Assert.That(Text(reports)).IsEqualTo("L1 L2 L3 P1/? L4 P2/? L5 P3/3 L6");
    }

    // A PAGE field in the body lays the document out twice; the second pass must not start the count
    // over, so layout's numbers only ever rise.
    [Test]
    public async Task Layout_never_counts_backwards_when_a_page_field_lays_out_twice()
    {
        var reports = new List<ExportProgress>();
        using var docx = PageTextTests.BuildDocument(
            PageTextTests.Paragraph("First"),
            PageTextTests.PageBreak(),
            PageTextTests.Field(" PAGE "));

        PdfDocumentConverter.ConvertToPdf(docx, Options(reports));

        await Assert.That(Text(reports)).IsEqualTo(Expected(2));
    }

    [Test]
    public async Task No_callback_is_no_change()
    {
        var input = Input(streamed);
        var withReports = PdfDocumentConverter.ConvertToPdf(input, Options([]));
        var without = PdfDocumentConverter.ConvertToPdf(input, Options([]) with
        {
            OnProgress = null
        });

        await Assert.That(withReports.SequenceEqual(without)).IsTrue();
    }
}
