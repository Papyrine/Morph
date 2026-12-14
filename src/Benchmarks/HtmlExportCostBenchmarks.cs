/// <summary>
/// The HTML export's own costs, one case to each: the fonts it reads (a resolver per export, the faces
/// of the font directory read from disk, the bundled outlines an envelope WordArt draws with), the
/// charts that each measured their labels with a resolver of their own, the pictures repeated across a
/// page, and the layout pass a drawing hung below the bottom margin asks for. Each document is parsed
/// once in setup, and the export is set up as production sets it up: with a font directory.
///
/// The layout cases measure what every rendered output pays for the same fonts: a resolver and a
/// layout of the whole document, as a conversion to images or PDF makes them.
/// </summary>
[MemoryDiagnoser]
[GroupBenchmarksBy(BenchmarkLogicalGroupRule.ByCategory)]
public class HtmlExportCostBenchmarks
{
    static readonly string inputs = (ProjectFiles.SolutionDirectory + "Tests" + "Inputs" + "word").FullPath;
    static readonly string fontDirectory = (ProjectFiles.SolutionDirectory + "Fonts").FullPath;

    static readonly HtmlExportOptions options = new()
    {
        FontDirectory = fontDirectory
    };

    WordDocument resume = null!;
    WordDocument newsletter = null!;
    WordDocument charts = null!;
    WordDocument wordArt = null!;
    WordDocument cards = null!;
    WordDocument labels = null!;
    WordDocument repeatedImage = null!;
    WordDocument hungDrawing = null!;

    static WordDocument Load(string name) =>
        new(Path.Combine(inputs, name, "input.docx"));

    [GlobalSetup]
    public void Setup()
    {
        resume = Load("resumes/14");
        newsletter = Load("newsletters/01");
        charts = Load("chart_column_line");
        wordArt = Load("wordart");
        cards = Load("cards/19");
        labels = Load("labels/11");
        repeatedImage = new(new MemoryStream(BenchmarkDocs.RepeatedImage));
        hungDrawing = Load("wedding/02");
    }

    // M-P3, M-P5: a resolver for the line heights of headings and empty paragraphs, and the faces of
    // the font directory the document names.
    [Benchmark]
    [BenchmarkCategory("Fonts")]
    public string Html_Resume() => resume.ExportToHtml(options);

    [Benchmark]
    [BenchmarkCategory("Fonts")]
    public string Html_Newsletter() => newsletter.ExportToHtml(options);

    // M-P2: two charts, each of which built a resolver of its own for its labels.
    [Benchmark]
    [BenchmarkCategory("Charts")]
    public string Html_Charts() => charts.ExportToHtml(options);

    // M-P4: nine envelope WordArt, drawn from the bundled faces' glyph outlines.
    [Benchmark]
    [BenchmarkCategory("WordArt")]
    public string Html_EnvelopeWordArt() => wordArt.ExportToHtml(options);

    // M-P6: a page of pictures that are nearly all one image.
    [Benchmark]
    [BenchmarkCategory("Images")]
    public string Html_Cards() => cards.ExportToHtml(options);

    [Benchmark]
    [BenchmarkCategory("Images")]
    public string Html_Labels() => labels.ExportToHtml(options);

    [Benchmark]
    [BenchmarkCategory("Images")]
    public string Html_RepeatedImage() => repeatedImage.ExportToHtml(options);

    // M-P1: a drawing hung further below its paragraph than the bottom margin, past a page of
    // content, which is the one case that lays the document out.
    [Benchmark]
    [BenchmarkCategory("LayoutPass")]
    public string Html_HungDrawing() => hungDrawing.ExportToHtml(options);

    // M-P5 beyond the HTML export: a rendered output's resolver and layout.
    [Benchmark]
    [BenchmarkCategory("Layout")]
    public int Layout_Resume() => Layout(resume);

    [Benchmark]
    [BenchmarkCategory("Layout")]
    public int Layout_Newsletter() => Layout(newsletter);

    static int Layout(WordDocument document)
    {
        var parsed = document.Document;
        using var fonts = LayoutFonts.CreateResolver(fontDirectory, null);
        var measurer = new CanonicalParagraphMeasurer(LayoutFonts.ToDelegate(fonts), DefaultFontSettings.FontWidthScale, parsed.Compatibility, LayoutFonts.Covers(fonts));
        return new Fragmenter(measurer, parsed.Compatibility)
            .Layout(parsed.Elements, parsed.PageSettings, parsed.Header, parsed.Footer, parsed.FirstPageHeader, parsed.FirstPageFooter, parsed.EvenPageHeader, parsed.EvenPageFooter, bookmarks: parsed.Bookmarks)
            .Pages.Count;
    }
}
