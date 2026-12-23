/// <summary>
/// What one edit in <c>MorphEditor</c> costs, stage by stage. Every edit that changes the pages goes
/// file → parse → layout → reload (<c>MorphViewer.ShowAsync</c>), so typing a single character into a
/// paragraph pays for all of:
/// <list type="number">
/// <item><c>Rewrite</c> — open the package, rewrite the paragraph, save the package back to bytes</item>
/// <item><c>Open</c> — parse with sources traced, and lay out the whole document</item>
/// <item><c>TextLayers</c> — the source index and every page's text layer, built eagerly on open</item>
/// <item><c>Outline</c> / <c>Review</c> — the file read again, twice, for editing and for the review pane</item>
/// <item><c>EditMap</c> — every paragraph's box read off the laid-out tree</item>
/// </list>
/// <c>RoundTrip</c> is the sum as <c>MorphViewer.Open</c> runs it, after the edit. The stages are
/// separate so a change to one is visible rather than lost in the others. <c>Open</c> is taken apart
/// again into <c>Parse</c>, <c>Layout</c> and <c>Placing</c>: the last is a layout with every
/// paragraph's lines already broken, so <c>Layout</c> less <c>Placing</c> is what measuring costs,
/// and what would be saved were it kept from one edit to the next.
///
/// The document parameter spans what the editor sees: a one-page letter, the 12-page synthetic
/// document, a 5.5MB newsletter whose pictures every save has to re-zip, and four of
/// <see cref="LongDocuments"/>, hundreds of pages long. Those take seconds an operation: pick
/// documents with <c>--filter</c> and BenchmarkDotNet's parameter filters rather than running all.
/// </summary>
[MemoryDiagnoser]
[GroupBenchmarksBy(BenchmarkLogicalGroupRule.ByCategory)]
public class EditBenchmarks
{
    static readonly string inputsDir = (ProjectFiles.SolutionDirectory + "Tests" + "Inputs" + "word").FullPath;
    static readonly string fontDirectory = (ProjectFiles.SolutionDirectory + "Fonts").FullPath;
    static readonly EditOptions plain = new("Ann", new(2026, 10, 20, 9, 0, 0, TimeSpan.Zero), Track: false);

    static readonly EditOptions tracked = plain with
    {
        Track = true
    };

    [Params("letter", "twelve-pages", "newsletter", "long-text", "long-tables", "long-table", "long-contents")]
    public string Document { get; set; } = "";

    byte[] bytes = [];
    int paragraph;
    NewParagraph[] typed = [];
    PagedDocument? opened;
    DocumentOutline outline = DocumentOutline.Empty;
    ImageExportOptions options = new();
    ParsedDocument? parsed;
    FontResolver<FontMetrics>? fonts;
    CanonicalParagraphMeasurer? measurer;
    MeasureMemory? memory;
    byte[] editedBytes = [];
    string before = "";
    string after = "";
    SourcePosition boldStart;
    SourcePosition boldEnd;

    [GlobalSetup]
    public void Setup()
    {
        bytes = Document switch
        {
            "letter" => File.ReadAllBytes(Path.Combine(inputsDir, "letters", "01", "input.docx")),
            "twelve-pages" => BenchmarkDocs.HeaderLogoRaster,
            "newsletter" => File.ReadAllBytes(Path.Combine(inputsDir, "newsletters", "03", "input.docx")),
            "long-text" => LongDocuments.Text(4000),
            "long-tables" => LongDocuments.Tables(150, 50),
            "long-table" => LongDocuments.OneTable(1200),
            "long-contents" => LongDocuments.Contents(60, 60),
            _ => throw new ArgumentOutOfRangeException(nameof(Document))
        };

        outline = DocumentOutline.Read(bytes);

        // The longest editable paragraph of the body, with a character typed at its end: what a
        // keystroke's commit hands DocumentEditor.Rewrite.
        var target = outline.Paragraphs
            .Where(_ => _.Part == ReviewPart.Body && _.Units.Any(_ => _.Editable))
            .MaxBy(_ => _.Length)!;
        paragraph = target.Ordinal;
        var items = target.Units
            .Select((unit, index) => new NewItem(index, unit.Editable ? unit.Text : null))
            .ToList();
        var last = items.FindLastIndex(_ => _.Text != null);
        items[last] = items[last] with
        {
            Text = items[last].Text + "x"
        };
        typed = [new(items)];

        // The paragraph's first text unit, made bold: a ribbon command on a selection.
        var first = target.Units.First(_ => _.Editable);
        boldStart = new(first.Run, first.Start);
        boldEnd = new(first.Run, first.Start + first.Text.Length);

        before = string.Concat(target.Units.Select(_ => _.Text));
        after = before.Insert(before.Length / 2, "x");

        opened = PagedDocument.Open(bytes, InputFormat.Docx, fontDirectory, traceSources: true);

        // The document parsed once, and laid out once with a measurer that is then kept: its cache
        // holds every paragraph's lines, keyed on the very elements of this parse (Placing).
        options = ConversionService.ImageOptions(96, fontDirectory);
        parsed = ParseDocument();
        fonts = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        measurer = Measurer(fonts, parsed);
        LayOut(measurer, parsed);

        // And a memory that has laid the file out as it was, for laying it out as edited (Remembered).
        editedBytes = DocumentEditor.Rewrite(bytes, paragraph, typed, plain).Document;
        memory = new(options.FontDirectory, options.FontFallback, options.FontWidthScale);
        LayOut(memory.For(parsed), parsed);
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        opened?.Dispose();
        fonts?.Dispose();
    }

    internal int Pages => opened?.PageCount ?? 0;

    ParsedDocument ParseDocument()
    {
        using var stream = new MemoryStream(bytes);
        return DocumentConverter.Parse(stream, options.DefaultFont, options.UseLetterPageSize, captureSources: true, options.Culture);
    }

    CanonicalParagraphMeasurer Measurer(FontResolver<FontMetrics> resolver, ParsedDocument document) =>
        LayoutFonts.Measurer(resolver, options.FontWidthScale, document.Compatibility);

    // The layout as ImageSharpDocumentConverter.LayoutSteps runs it, less what it does to the pages
    // afterwards (comments in the margin, a crop), which no document here has.
    internal static LaidOutDocument LayOut(CanonicalParagraphMeasurer measurer, ParsedDocument document) =>
        new Fragmenter(measurer, document.Compatibility).Layout(
            document.Elements,
            document.PageSettings,
            document.Header,
            document.Footer,
            document.FirstPageHeader,
            document.FirstPageFooter,
            document.EvenPageHeader,
            document.EvenPageFooter,
            DocumentNotes.From(document),
            document.Bookmarks);

    [Benchmark]
    [BenchmarkCategory("Edit")]
    public byte[] Rewrite() =>
        DocumentEditor.Rewrite(bytes, paragraph, typed, plain).Document;

    /// <summary>The edit as the viewer makes it: reading the review and the outline off its package.</summary>
    [Benchmark]
    [BenchmarkCategory("Edit")]
    public byte[] RewriteCaptured()
    {
        using var capture = DocumentReading.Capture();
        return DocumentEditor.Rewrite(bytes, paragraph, typed, plain).Document;
    }

    [Benchmark]
    [BenchmarkCategory("Edit")]
    public byte[] RewriteTracked() =>
        DocumentEditor.Rewrite(bytes, paragraph, typed, tracked).Document;

    [Benchmark]
    [BenchmarkCategory("Edit")]
    public byte[] Format() =>
        DocumentEditor.Format(bytes, boldStart, boldEnd, new(Bold: true), plain);

    [Benchmark]
    [BenchmarkCategory("Edit")]
    public byte[] SetTracking() =>
        DocumentEditor.SetTracking(bytes, true);

    [Benchmark]
    [BenchmarkCategory("Edit")]
    public int Diff() =>
        TextDiff.Compare(before, after).Count;

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Open()
    {
        using var document = PagedDocument.Open(bytes, InputFormat.Docx, fontDirectory, traceSources: true);
        return document.PageCount;
    }

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Parse() =>
        ParseDocument().Elements.Count;

    /// <summary>A layout from nothing: the fonts read, every paragraph broken into lines, and placed.</summary>
    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Layout()
    {
        using var resolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        return LayOut(Measurer(resolver, parsed!), parsed!).Pages.Count;
    }

    /// <summary>
    /// A layout by the measurer that has laid these very elements out before, so that no paragraph is
    /// broken into lines again: what is left is placing them, and working out each table's geometry,
    /// which a flow keeps only for itself. A paragraph with a page field is the exception, being made
    /// afresh for the second pass.
    /// </summary>
    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Placing() =>
        LayOut(measurer!, parsed!).Pages.Count;

    /// <summary>
    /// The edited file parsed and laid out by a measurer that laid the file out before the edit and
    /// remembers what it measured (<see cref="MeasureMemory"/>), as the editor lays an edit out: against
    /// <c>Parse</c> and <c>Layout</c> together, which is the same work by a measurer that knows nothing.
    /// </summary>
    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Remembered()
    {
        using var stream = new MemoryStream(editedBytes);
        var document = DocumentConverter.Parse(stream, options.DefaultFont, options.UseLetterPageSize, captureSources: true, options.Culture);
        return LayOut(memory!.For(document), document).Pages.Count;
    }

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Pictures()
    {
        var count = 0;
        for (var page = 0; page < opened!.PageCount; page++)
        {
            count += opened.Pictures(page, outline).Count;
        }

        return count;
    }

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int TextLayers()
    {
        // A layer is cached on its document, so each iteration needs one that has built none.
        using var document = PagedDocument.Open(bytes, InputFormat.Docx, fontDirectory, traceSources: true);
        var length = 0;
        for (var index = 0; index < document.PageCount; index++)
        {
            length += document.TextLayer(index).Json.Length;
        }

        return length;
    }

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Outline() =>
        DocumentOutline.Read(bytes).Paragraphs.Count;

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int Review() =>
        DocumentReview.Read(bytes).Changes.Count;

    /// <summary>Both of the above from one opening of the package, as the viewer reads them.</summary>
    [Benchmark]
    [BenchmarkCategory("Reload")]
    public int ReviewAndOutline()
    {
        var (review, read) = DocumentReading.Read(bytes);
        return review.Changes.Count + read.Paragraphs.Count;
    }

    [Benchmark]
    [BenchmarkCategory("Reload")]
    public object EditMap() =>
        opened!.Edits(outline);

    /// <summary>Everything after the edit, as <c>MorphViewer.Open</c> runs it.</summary>
    [Benchmark]
    [BenchmarkCategory("RoundTrip")]
    public int RoundTrip()
    {
        byte[] edited;
        using (DocumentReading.Capture())
        {
            edited = DocumentEditor.Rewrite(bytes, paragraph, typed, plain).Document;
        }

        using var document = PagedDocument.Open(edited, InputFormat.Docx, fontDirectory, traceSources: true);
        var length = 0;
        for (var index = 0; index < document.PageCount; index++)
        {
            length += document.TextLayer(index).Json.Length;
        }

        var (review, read) = DocumentReading.Read(edited);
        var map = document.Edits(read);
        return length + review.Comments.Count + map.GetHashCode();
    }
}
