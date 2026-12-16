namespace Morph;

/// <summary>
/// Shows a Word, Excel or PowerPoint file the way a browser shows a PDF — without converting it to anything.
/// Pages render on demand as they scroll into view, sharpening when zoomed, and every word on them is
/// selectable, copyable and findable. The toolbar mirrors a browser PDF viewer: a thumbnail sidebar, page
/// navigation, zoom presets and fit modes, rotation, find, presentation mode, printing, download and open.
/// A Word document's comments and tracked changes open in a review pane beside the pages, where they can
/// be answered, resolved, accepted and rejected; Download then saves the document as edited.
///
/// The file comes from <see cref="Source"/> (with <see cref="FileName"/>), from <see cref="Url"/>, or from
/// the user — the Open button, a file dropped on the viewer, or a bundled sample. It is parsed and laid out
/// once; after that only the pages in view are painted, one at a time, so a long document opens fast and
/// stays responsive on the single-threaded WebAssembly runtime.
///
/// The viewer fills its container: give it a height (the stylesheet defaults to 80vh). The host needs the
/// same setup as <see cref="MorphConverter"/> — <c>AddMorph()</c>, a base-addressed <see cref="HttpClient"/>
/// and the stylesheet.
/// </summary>
public partial class MorphViewer : IAsyncDisposable
{
    /// <summary>The file to show. Changing the reference opens the new file. Needs <see cref="FileName"/>.</summary>
    [Parameter]
    public byte[]? Source { get; set; }

    /// <summary>
    /// The file's name: its extension says which format <see cref="Source"/> is (the bytes alone cannot),
    /// and it names the file the Download button saves.
    /// </summary>
    [Parameter]
    public string? FileName { get; set; }

    /// <summary>A file to fetch and show, when <see cref="Source"/> is not set. Fetched with the injected <see cref="HttpClient"/>.</summary>
    [Parameter]
    public string? Url { get; set; }

    /// <summary>Whether the toolbar offers Open (and a dropped file opens). Default true.</summary>
    [Parameter]
    public bool ShowOpenFile { get; set; } = true;

    /// <summary>Whether the empty viewer offers the bundled sample document, workbook and deck. Default false.</summary>
    [Parameter]
    public bool ShowSamples { get; set; }

    /// <summary>
    /// Whether the toolbar offers Download, which saves the file — as it was opened, or as the reader
    /// has since edited it in the review pane. Default true.
    /// </summary>
    [Parameter]
    public bool ShowDownload { get; set; } = true;

    /// <summary>Whether the toolbar offers Print. Default true.</summary>
    [Parameter]
    public bool ShowPrint { get; set; } = true;

    /// <summary>The zoom a file opens at. Default <see cref="ViewerZoom.Auto"/>.</summary>
    [Parameter]
    public ViewerZoom InitialZoom { get; set; } = ViewerZoom.Auto;

    /// <summary>The 1-based page (or slide) a file opens at. Default 1.</summary>
    [Parameter]
    public int InitialPage { get; set; } = 1;

    /// <summary>Resolution pages are printed at. Default 150; lowered automatically for a very long document.</summary>
    [Parameter]
    public int PrintDpi { get; set; } = 150;

    /// <summary>
    /// The highest resolution a page renders at when zoomed in, in DPI. Default 288 — sharp at 200% on a
    /// high-density screen without holding enormous images in the browser's memory.
    /// </summary>
    [Parameter]
    public int MaxRenderDpi { get; set; } = 288;

    /// <summary>Largest file the viewer will read, in bytes. Default 25 MB.</summary>
    [Parameter]
    public long MaxFileSize { get; set; } = 25 * 1024 * 1024;

    /// <summary>
    /// Whether an unexpected failure offers a pre-filled GitHub issue link against the Morph repository.
    /// </summary>
    [Parameter]
    public bool ShowIssueLink { get; set; } = true;

    /// <summary>
    /// Whether pages — on screen, in the sidebar and in print — are drawn as SVG the browser rasterises
    /// (<see cref="SvgPainter"/>) rather than as PNGs painted on the WebAssembly runtime, which takes tens
    /// of milliseconds a page rather than most of a second, and needs no new render at another zoom. A
    /// page the SVG cannot carry whole is still painted as a PNG. Default true.
    /// </summary>
    [Parameter]
    public bool VectorPages { get; set; } = true;

    /// <summary>
    /// For measuring <see cref="VectorPages"/>: each page shown as SVG is also painted as the PNG it
    /// replaces, unseen, and both times are written to the browser's console. Default false.
    /// </summary>
    [Parameter]
    public bool MeasurePaint { get; set; }

    /// <summary>
    /// The culture the editor's dates are spelt in: the formats its Date and Time dialog offers first,
    /// and the month and day names a date is written with. When <c>null</c> (the default) it is
    /// <see cref="CultureInfo.CurrentCulture"/> — or, where that has no culture data (a WebAssembly app
    /// published with <c>InvariantGlobalization</c>), how the reader's browser spells a date. Pass
    /// <see cref="CultureInfo.InvariantCulture"/> to offer Word's own list alone.
    /// </summary>
    [Parameter]
    public CultureInfo? Culture { get; set; }

    /// <summary>Extra CSS classes for the root element, alongside the <c>viewer</c> class.</summary>
    [Parameter]
    public string? Class { get; set; }

    /// <summary>Any other attribute, splatted onto the root element.</summary>
    [Parameter(CaptureUnmatchedValues = true)]
    public IReadOnlyDictionary<string, object>? AdditionalAttributes { get; set; }

    // A page image's pixel budget: A4 at 288 DPI is 7.7 megapixels, and a poster-sized sheet drops its DPI
    // rather than asking the browser to hold a hundred-megapixel decode.
    const int maxPagePixels = 16_000_000;

    // A print run's total, so a very long document prints at a lower resolution rather than exhausting
    // memory — roughly 180 A4 pages at 150 DPI.
    const double maxPrintPixels = 400_000_000;

    static readonly double[] zoomPresets = [0.5, 0.75, 1, 1.25, 1.5, 2, 3, 4];

    internal ElementReference root;
    ElementReference findInput;
    DotNetObjectReference<MorphViewer>? selfReference;
    readonly TaskCompletionSource<ViewerHandle> attached = new(TaskCreationOptions.RunContinuationsAsynchronously);
    ViewerHandle? handle;

    PagedDocument? document;
    TextSearch? search;
    int generation;
    int documentId;
    byte[]? sourceBytes;
    internal string? fileName;
    internal InputFormatInfo? sourceInfo;
    internal int pageCount;
    double[] pageSizes = [];

    // The view as the script last reported it.
    internal int currentPage = 1;
    string pageInput = "1";
    internal double scale = 1;
    string zoomMode = "auto";
    internal bool sidebarOpen;
    internal bool presenting;

    internal bool findOpen;
    bool focusFind;
    string findQuery = "";
    bool matchCase;
    bool searchPending;
    IReadOnlyList<TextMatch> matches = [];
    int currentMatch = -1;
    CancelSource? searchDelay;

    int[] renderQueue = [];
    bool rendering;

    // How long the work of opening a file goes on before it lets the browser in; without end where the
    // work is on a thread of its own. The tests set it, to be let in.
    internal TimeSpan turn = OperatingSystem.IsBrowser() ? Pacer.BrowserTurn : Timeout.InfiniteTimeSpan;

    static readonly TimeSpan progressInterval = TimeSpan.FromMilliseconds(250);
    long progressDrawn;
    ConversionProgress? progress;

    internal bool busy;
    string? progressLabel;
    string? progressDetail;
    bool printing;
    CancelSource? printCancel;

    // The opening under way, which its Cancel button, a file opened over it, and the viewer going all end
    // (OpenAsync). Null while nothing is opening.
    CancelSource? openCancel;

    internal string? errorMessage;
    internal string? issueUrl;
    string? userAgent;
    byte[]? openedSource;
    string? openedUrl;
    bool disposed;

    // Cancelled on dispose, so a render loop parked between pages stops at once.
    readonly CancelSource lifetime = new();

    internal bool HasDocument => document is not null;

    // Whether a file the host handed in is still to be opened. The first render comes before the
    // parameters are acted on (OnInitializedAsync waits on the browser), and what is shown while nothing
    // is open is not for a reader whose file is on its way.
    bool Awaiting
    {
        get
        {
            if (Source is { } bytes)
            {
                return !ReferenceEquals(bytes, openedSource) &&
                       !ReferenceEquals(bytes, emitted);
            }

            return Url is { } url &&
                   url != openedUrl;
        }
    }

    // Whether the pages give way to the progress bar.
    bool Opening => busy || (Awaiting && !HasDocument);

    string RootClass
    {
        get
        {
            if (Class is {Length: > 0} extra)
            {
                return $"viewer {extra}";
            }

            return "viewer";
        }
    }

    string PageNoun => sourceInfo?.PageNoun ?? "page";

    internal string PageNounTitle => char.ToUpperInvariant(PageNoun[0]) + PageNoun[1..];

    string ZoomValue
    {
        get
        {
            if (zoomMode != "custom")
            {
                return zoomMode;
            }

            if (zoomPresets.FirstOrDefault(_ => Math.Abs(_ - scale) < 0.001) is > 0 and var preset)
            {
                return preset.ToString(CultureInfo.InvariantCulture);
            }

            return "custom";
        }
    }

    // The fit the pages are zoomed to, for the editor's View › Zoom buttons; null for a percentage.
    internal ViewerZoom? Zoom =>
        zoomMode switch
        {
            "page-fit" => ViewerZoom.PageFit,
            "page-width" => ViewerZoom.PageWidth,
            "page-actual" => ViewerZoom.ActualSize,
            "auto" => ViewerZoom.Auto,
            _ => null
        };

    internal Task ZoomToAsync(ViewerZoom zoom) =>
        Call(_ => _.SetZoomAsync(ZoomName(zoom)));

    string FindStatus
    {
        get
        {
            if (string.IsNullOrWhiteSpace(findQuery) || searchPending)
            {
                return "";
            }

            if (matches.Count == 0)
            {
                return "No results";
            }

            return $"{currentMatch + 1} of {matches.Count}{(matches.Count == TextSearch.MaxMatches ? "+" : "")}";
        }
    }

    protected override async Task OnInitializedAsync()
    {
        // Warm the fonts while nothing is open yet — see MorphConverter. Deliberately not awaited.
        _ = WarmFontsAsync();
        userAgent = await Interop.UserAgentAsync();
    }

    async Task WarmFontsAsync()
    {
        try
        {
            await FontStore.EnsureAsync(Http);
        }
        catch
        {
            // The open path retries and reports it against the file that needed it.
        }
    }

    protected override Task OnParametersSetAsync()
    {
        if (Source is { } bytes)
        {
            if (ReferenceEquals(bytes, emitted))
            {
                // The file as the reader last edited it, handed back by the host: it is already open.
                openedSource = bytes;
            }
            else if (!ReferenceEquals(bytes, openedSource))
            {
                openedSource = bytes;
                var name = FileName;
                _ = OpenOrAskAsync(() => OpenSourceAsync(bytes, name));
            }
        }
        else if (Url is { } url &&
                 url != openedUrl)
        {
            openedUrl = url;
            _ = OpenOrAskAsync(() => OpenUrlAsync(url));
        }

        return Task.CompletedTask;
    }

    // Another file opened over edits not saved — chosen, dropped, or handed in as Source or Url — waits
    // for the reader to say what becomes of them, as New does (MorphEditor asks, AskBeforeOpen); the
    // viewer, which keeps no draft, opens it at once.
    internal async Task OpenOrAskAsync(Func<Task> open)
    {
        if (AskBeforeOpen(open))
        {
            await InvokeAsync(StateHasChanged);
            return;
        }

        await open();
    }

    // Whether opening has to wait on the reader, who is then asked; open is what to do once they agree.
    internal virtual bool AskBeforeOpen(Func<Task> open) => false;

    protected override async Task OnAfterRenderAsync(bool firstRender)
    {
        if (firstRender)
        {
            selfReference = DotNetObjectReference.Create(this);
            try
            {
                handle = await Interop.AttachViewerAsync(root, selfReference, MaxRenderDpi, maxPagePixels);
                attached.TrySetResult(handle);
            }
            catch (Exception exception)
            {
                attached.TrySetException(exception);
                ReportError("Could not start the viewer", exception);
                StateHasChanged();
            }
        }

        await SyncAbilitiesAsync();

        if (focusFind)
        {
            focusFind = false;
            if (focusReplace)
            {
                focusReplace = false;
                await replaceInput.FocusAsync();
            }
            else if (handle is { } selecting)
            {
                await selecting.SelectFindAsync();
            }
            else
            {
                await findInput.FocusAsync();
            }
        }

        if (focusDraft)
        {
            focusDraft = false;
            if (draft != null)
            {
                await draftInput.FocusAsync();
            }
        }

        if (revealKey is { } key &&
            handle is { } viewer)
        {
            revealKey = null;
            try
            {
                await viewer.RevealReviewCardAsync(key);
            }
            catch (JSDisconnectedException)
            {
                // The page is gone.
            }
        }
    }

    // Whether Ctrl+S has anything to do: save where the host takes the file, else download it.
    internal bool CanSave => SavesInPlace || ShowDownload;

    (bool Save, bool Print)? abilitiesSent;

    // The keys the script binds do only what the toolbar offers (MorphWopi's DisableExport and
    // DisablePrint take Download and Print away): told to the script whenever that changes.
    async Task SyncAbilitiesAsync()
    {
        var abilities = (CanSave, ShowPrint);
        if (handle is not { } viewer ||
            abilitiesSent == abilities)
        {
            return;
        }

        abilitiesSent = abilities;
        try
        {
            await viewer.SetAbilitiesAsync(abilities.CanSave, abilities.ShowPrint);
        }
        catch (JSDisconnectedException)
        {
            // The page is gone.
        }
    }

    async Task OpenSourceAsync(byte[] bytes, string? name)
    {
        if (name is null)
        {
            errorMessage = "Set FileName alongside Source: its extension says whether the bytes are a .docx, .xlsx or .pptx.";
            issueUrl = null;
            await InvokeAsync(StateHasChanged);
            return;
        }

        try
        {
            BeginBusy($"Opening {name}…");
            var fontDirectory = await FontStore.EnsureAsync(Http);
            await OpenAsync(bytes, name, fontDirectory);
        }
        catch (Exception exception)
        {
            EndBusy();
            ReportError($"Could not open '{name}'", exception);
            await InvokeAsync(StateHasChanged);
        }
    }

    async Task OpenUrlAsync(string url)
    {
        var name = FileName ?? Path.GetFileName(url.Split('?', '#')[0]);
        try
        {
            BeginBusy($"Downloading {name}…");
            var bytes = await Http.GetByteArrayAsync(url);
            var fontDirectory = await FontStore.EnsureAsync(Http);
            await OpenAsync(bytes, name, fontDirectory);
        }
        catch (Exception exception)
        {
            EndBusy();
            ReportError($"Could not load '{url}'", exception);
            StateHasChanged();
        }
    }

    internal async Task OnFileSelectedAsync(InputFileChangeEventArgs args)
    {
        var file = args.File;
        if (ConversionService.Detect(file.Name) is null)
        {
            // User error rather than a bug, so no "report an issue" prompt.
            errorMessage = UnreadableMessage(file.Name);
            issueUrl = null;
            return;
        }

        // Read first, while the browser still holds the file, whatever the reader then says about
        // the edits it would replace.
        byte[] bytes;
        try
        {
            BeginBusy($"Reading {file.Name}…");
            await using var stream = file.OpenReadStream(MaxFileSize);
            using var memory = new MemoryStream();
            await stream.CopyToAsync(memory, lifetime.Token);
            bytes = memory.ToArray();
        }
        catch (Exception exception)
        {
            EndBusy();
            ReportError($"Could not read '{file.Name}'", exception);
            return;
        }

        EndBusy();
        var name = file.Name;
        await OpenOrAskAsync(() => OpenReadAsync(bytes, name));
    }

    async Task OpenReadAsync(byte[] bytes, string name)
    {
        try
        {
            BeginBusy($"Opening {name}…");
            var fontDirectory = await FontStore.EnsureAsync(Http);
            await OpenAsync(bytes, name, fontDirectory);
        }
        catch (Exception exception)
        {
            EndBusy();
            ReportError($"Could not read '{name}'", exception);
            await InvokeAsync(StateHasChanged);
        }
    }

    internal async Task LoadSampleAsync(InputFormatInfo info)
    {
        try
        {
            BeginBusy($"Downloading sample {info.DisplayName}…");
            var bytes = await Http.GetByteArrayAsync(info.SampleAsset);
            var fontDirectory = await FontStore.EnsureAsync(Http);
            await OpenAsync(bytes, info.SampleFileName, fontDirectory);
        }
        catch (Exception exception)
        {
            EndBusy();
            ReportError($"Could not load the sample {info.DisplayName}", exception);
        }
    }

    static string UnreadableMessage(string name) =>
        $"Can't read '{name}'. Open a Word .docx, Excel .xlsx or PowerPoint .pptx file.";

    // Every way in ends here. Internal so the tests can hand it a font directory directly: FontStore's
    // in-memory directory only exists inside the browser.
    internal async Task OpenAsync(byte[] bytes, string name, string fontDirectory)
    {
        errorMessage = null;
        issueUrl = null;
        if (ConversionService.Detect(name) is not { } info)
        {
            EndBusy();
            errorMessage = UnreadableMessage(name);
            await InvokeAsync(StateHasChanged);
            return;
        }

        var opening = ++generation;

        // The opening before this one ends, its parse too where the work has a thread of its own.
        // This one's is set before the overlay is drawn, which offers Cancel while it is.
        openCancel?.Cancel();
        using var cancel = CancelSource.CreateLinkedTokenSource(lifetime.Token);
        openCancel = cancel;
        await CloseDocumentAsync();
        BeginBusy($"Opening {info.DisplayName}…");
        try
        {
            // Nothing is drawn once the work below has the one thread, and Task.Run is no pause to draw
            // in: the browser may run it ahead of its next frame, and the reader would then look at
            // what was there before for as long as it takes.
            var viewer = await attached.Task;
            await viewer.PaintedAsync();
            if (opening != generation || disposed)
            {
                return;
            }

            // Parse, lay out and read every page's text; the pages themselves paint later, on demand.
            var pages = 0;
            var pacer = new Pacer(turn, () => PauseOpeningAsync(viewer, opening, info, pages, cancel.Token));
            // What is measured of this file is kept for as long as it is open, for the layouts its edits ask for.
            var remembered = Remember(info.Format, fontDirectory);
            var opened = await Task.Run(() => OpenFileAsync(bytes, info.Format, fontDirectory, !ReadOnly, pacer, _ => pages = _, remembered, cancel.Token), cancel.Token);
            if (opening != generation ||
                disposed ||
                cancel.IsCancellationRequested)
            {
                opened.Document.Dispose();
                return;
            }

            Adopt(opened);
            sourceBytes = bytes;
            savedBytes = bytes;
            caretParagraph = null;
            fileName = name;
            sourceInfo = info;
            opens++;
            pagesStale = false;
            this.fontDirectory = fontDirectory;
            currentPage = Math.Clamp(InitialPage, 1, Math.Max(1, pageCount));
            pageInput = currentPage.ToString(CultureInfo.InvariantCulture);

            documentId = opening;
            await viewer.LoadAsync(opening, pageSizes, currentPage - 1, ZoomName(InitialZoom), info.PageNoun);
            await viewer.SetPicturesAsync(opening, opened.Pictures);
            if (Editing)
            {
                await viewer.SetLinesAsync(opening, opened.Edits.LineBoxes());
            }

            await PushPresenceAsync();

            if (findOpen &&
                !string.IsNullOrWhiteSpace(findQuery))
            {
                await RunSearchAsync();
            }

            // The pane stays open from one Word document to the next, and opens by itself only where
            // the host asked and there is something in it.
            var hasReview = review.Comments.Count > 0 || review.Changes.Count > 0;
            reviewOpen = ShowReview &&
                         IsWord &&
                         (reviewOpen || (OpenReview &&
                                         hasReview));
            BuildEntries();
            await viewer.SetReviewModeAsync(reviewOpen);
            await PushReviewAsync(false);

            // The editor edits every Word document that allows it.
            editOpen = Editing &&
                       CanWrite;
            await viewer.SetEditModeAsync(editOpen);
            await DocumentOpenedAsync(viewer);
        }
        catch (OperationCanceledException)
            when (cancel.IsCancellationRequested)
        {
            // Cancelled by the reader, by a file opened over this one, or by the viewer going: nothing
            // is open, and nothing failed.
        }
        catch (Exception exception)
        {
            // Disposal cancels the open; that is not a failure to report.
            if (opening ==
                generation &&
                !disposed)
            {
                ReportError($"Could not open the {info.DisplayName}", exception);
            }
        }
        finally
        {
            if (ReferenceEquals(openCancel, cancel))
            {
                openCancel = null;
            }

            if (opening == generation)
            {
                EndBusy();
            }

            if (!disposed)
            {
                await InvokeAsync(StateHasChanged);
            }
        }
    }

    // The opening's Cancel: heard at its next pause, between two steps of the layout or of what is read
    // off it, or, where the work has a thread of its own, wherever it has got to.
    void CancelOpening() =>
        openCancel?.Cancel();

    // Between two turns of the work of opening (Pacer): the progress is shown, and the browser draws and
    // delivers what the reader did. What they did may have been to open something else, to cancel, or to
    // leave, and this file's work then ends here rather than after the pages nobody will see.
    async Task PauseOpeningAsync(ViewerHandle viewer, int opening, InputFormatInfo info, int pages, Cancel cancel)
    {
        if (pages > 0 &&
            Stopwatch.GetElapsedTime(progressDrawn) >= progressInterval)
        {
            progressDrawn = Stopwatch.GetTimestamp();
            await InvokeAsync(() =>
            {
                if (opening != generation || disposed)
                {
                    return;
                }

                // Kept for when the whole component is next drawn, which is not asked for here.
                progressDetail = $"{char.ToUpperInvariant(info.PageNoun[0])}{info.PageNoun[1..]} {pages}";
                progress?.Report(progressDetail);
            });
        }

        // A task of the browser's own, as between two pages painted (RenderLoopAsync), and asked for where
        // the script is called from, which this work may not be on.
        await InvokeAsync(() => viewer.PauseAsync(lifetime.Token).AsTask());
        cancel.ThrowIfCancellationRequested();
        if (opening != generation || disposed)
        {
            throw new OperationCanceledException();
        }
    }

    // A Word document is opened for editing first, and the parse and the reading of its review and
    // outline read that one package, which the first edit then starts from (DocumentReading.Prepare):
    // the body's XML is read once rather than three times. Where nothing will be edited the package is
    // let go once read. The cancel stops the parse, which has no pause for the pacer to end it at.
    static async Task<OpenedDocument> OpenFileAsync(byte[] bytes, InputFormat format, string fontDirectory, bool keep, Pacer pacer, Action<int>? onPage = null, MeasureMemory? memory = null, Cancel cancel = default)
    {
        if (format == InputFormat.Docx)
        {
            DocumentReading.Prepare(bytes);
        }

        try
        {
            return await LoadAsync(bytes, format, fontDirectory, pacer, onPage, memory, cancel);
        }
        finally
        {
            if (!keep)
            {
                DocumentReading.Release(bytes);
            }
        }
    }

    static async Task<OpenedDocument> LoadAsync(byte[] bytes, InputFormat format, string fontDirectory, Pacer pacer, Action<int>? onPage, MeasureMemory? memory, Cancel cancel)
    {
        var document = await PagedDocument.OpenAsync(bytes, format, fontDirectory, traceSources: true, pacer, onPage, memory, cancel);
        try
        {
            await document.TraceAsync(pacer);
            var count = document.PageCount;
            var sizes = new double[count * 2];
            for (var index = 0; index < count; index++)
            {
                sizes[2 * index] = document.WidthPoints(index);
                sizes[2 * index + 1] = document.HeightPoints(index);
            }

            var (review, outline) = ReviewAndOutline(bytes, format);
            await pacer.StepAsync();
            var edits = await EditsAsync(document, outline, pacer);
            var pictures = await PicturesAsync(document, outline, format, pacer);

            // A page's text layer is built when it is first wanted (PagedDocument.TextLayer): by the script
            // for a page it comes to, and here by a search, a selection or a comment's place.
            return new(document, sizes, review, new(count, _ => document.TextLayer(_).Sources), outline, edits, pictures);
        }
        catch
        {
            document.Dispose();
            throw;
        }
    }

    static async Task<double[]> PicturesAsync(PagedDocument document, DocumentOutline outline, InputFormat format, Pacer pacer)
    {
        if (format != InputFormat.Docx)
        {
            return [];
        }

        var numbers = new List<double>();
        for (var page = 0; page < document.PageCount; page++)
        {
            foreach (var picture in document.Pictures(page, outline))
            {
                numbers.AddRange([page, picture.X, picture.Y, picture.Width, picture.Height, picture.Paragraph, picture.Offset, picture.Behind ? 1 : 0]);
            }

            await pacer.StepAsync();
        }

        return [.. numbers];
    }

    // Both from one opening of the package. Should that fail, each is read on its own, so a document
    // that can be read for one and not the other still gets the one.
    static (DocumentReview Review, DocumentOutline Outline) ReviewAndOutline(byte[] bytes, InputFormat format)
    {
        if (format != InputFormat.Docx)
        {
            return (DocumentReview.Empty, DocumentOutline.Empty);
        }

        try
        {
            return DocumentReading.Read(bytes);
        }
        catch (Exception)
        {
            return (Review(bytes, format), Outline(bytes, format));
        }
    }

    // A document whose comments or revisions cannot be read is still a document that can be shown.
    static DocumentReview Review(byte[] bytes, InputFormat format)
    {
        if (format != InputFormat.Docx)
        {
            return DocumentReview.Empty;
        }

        try
        {
            return DocumentReview.Read(bytes);
        }
        catch (Exception)
        {
            return DocumentReview.Empty;
        }
    }

    // A document that cannot be read for editing is still a document that can be shown.
    static DocumentOutline Outline(byte[] bytes, InputFormat format)
    {
        if (format != InputFormat.Docx)
        {
            return DocumentOutline.Empty;
        }

        try
        {
            return DocumentOutline.Read(bytes);
        }
        catch (Exception)
        {
            return DocumentOutline.Empty;
        }
    }

    static async Task<EditMap> EditsAsync(PagedDocument document, DocumentOutline outline, Pacer pacer)
    {
        if (outline.Paragraphs.Count == 0)
        {
            return EditMap.Empty;
        }

        return await document.EditsAsync(outline, pacer);
    }

    void Adopt(OpenedDocument opened)
    {
        document = opened.Document;
        var text = opened.Document;
        search = new(() => Enumerable.Range(0, text.PageCount).Select(_ => text.TextLayer(_).Text));
        pageCount = opened.Document.PageCount;
        pageSizes = opened.Sizes;
        review = opened.Review;
        reviewMap = opened.Map;
        outline = opened.Outline;
        editMap = opened.Edits;
        session = null;
    }

    // What was measured of the open document, for the layout after an edit to it (MeasureMemory): a Word
    // document's only, and only where it can be edited.
    MeasureMemory? measured;

    MeasureMemory? Remember(InputFormat format, string fonts)
    {
        measured = null;
        if (format == InputFormat.Docx &&
            Editing)
        {
            var options = ConversionService.ImageOptions(96, fonts);
            measured = new(options.FontDirectory, options.FontFallback, options.FontWidthScale);
        }

        return measured;
    }

    async Task CloseDocumentAsync()
    {
        renderQueue = [];
        printCancel?.Cancel();
        searchDelay?.Cancel();
        matches = [];
        currentMatch = -1;
        if (document is { } open)
        {
            document = null;
            search = null;
            open.Dispose();
            if (handle is { } viewer)
            {
                try
                {
                    await viewer.UnloadAsync();
                }
                catch (JSDisconnectedException)
                {
                    // The page is gone.
                }
            }
        }

        sourceBytes = null;
        fileName = null;
        sourceInfo = null;
        pageCount = 0;
        pageSizes = [];
        documentId = 0;
        ResetReview();
        ResetEdit();
    }

    static string ZoomName(ViewerZoom zoom) =>
        zoom switch
        {
            ViewerZoom.PageFit => "page-fit",
            ViewerZoom.PageWidth => "page-width",
            ViewerZoom.ActualSize => "page-actual",
            _ => "auto"
        };

    // The render worker. The script sends the pages it wants, most wanted first, replacing its previous
    // wish list each time; this paints the head of the latest list, pushes it, and yields to the browser.

    /// <summary>Called from JavaScript with the pages to render next, as (kind, page, dpi) triples.</summary>
    [JSInvokable]
    public Task OnRenderQueue(int[] jobs) =>
        InvokeAsync(() =>
        {
            renderQueue = jobs;
            StartRenderLoop();
        });

    /// <summary>
    /// Called from JavaScript for a page's text layer, as JSON, when it comes to build it; null when the
    /// document is no longer the one asked about. Not a task: the script waits for it where it stands.
    /// </summary>
    [JSInvokable]
    public string? OnTextLayer(int documentId, int page)
    {
        if (documentId != this.documentId ||
            disposed ||
            document is not { } current ||
            page < 0 ||
            page >= current.PageCount)
        {
            return null;
        }

        return current.TextLayer(page).Json;
    }

    // Not awaited by the caller: the script's call returns at once, and the loop keeps going until the
    // queue runs dry — which the script refills as the view changes.
    void StartRenderLoop()
    {
        if (rendering || renderQueue.Length < 3)
        {
            return;
        }

        rendering = true;
        _ = RenderLoopAsync();
    }

    async Task RenderLoopAsync()
    {
        try
        {
            while (!disposed &&
                   !printing &&
                   renderQueue.Length >= 3 &&
                   document is { } current &&
                   handle is { } viewer)
            {
                // A task of the browser's own, not Task.Yield: the browser paints and delivers scroll and
                // input events between two pages — which is also what brings the script's next wish list
                // in. Nor Task.Delay, a browser timer that would wait 4ms or more before every page.
                await viewer.PauseAsync(lifetime.Token);
                if (disposed || printing || renderQueue.Length < 3 || !ReferenceEquals(current, document))
                {
                    continue;
                }

                var kind = renderQueue[0];
                var page = renderQueue[1];
                var dpi = renderQueue[2];
                renderQueue = renderQueue[3..];
                if (page < 0 || page >= current.PageCount || dpi <= 0)
                {
                    continue;
                }

                var stamp = documentId;
                if (VectorPages &&
                    await ShowVectorAsync(current, viewer, stamp, kind, page, dpi))
                {
                    continue;
                }

                byte[] png;
                try
                {
                    png = await Task.Run(() => current.RenderPage(page, dpi), lifetime.Token);
                }
                catch (ObjectDisposedException)
                {
                    // Another file opened mid-render.
                    continue;
                }
                catch (Exception exception)
                {
                    if (stamp == documentId &&
                        kind == 0)
                    {
                        await viewer.SetPageErrorAsync(stamp, page, $"This {PageNoun} could not be rendered: {exception.Message}");
                    }

                    continue;
                }

                if (stamp != documentId)
                {
                    continue;
                }

                if (kind == 0)
                {
                    await viewer.SetPageImageAsync(stamp, page, png, dpi);
                }
                else
                {
                    await viewer.SetThumbnailAsync(stamp, page, png);
                }
            }
        }
        catch (OperationCanceledException)
        {
            // Disposed.
        }
        catch (JSDisconnectedException)
        {
            // The page is gone.
        }
        finally
        {
            rendering = false;
        }
    }

    // A page or its thumbnail (kind 1) as SVG (VectorPages): false when the page has something only the
    // PNG painter draws, which the caller then paints. The pictures travel as one array and their lengths.
    async Task<bool> ShowVectorAsync(PagedDocument current, ViewerHandle viewer, int stamp, int kind, int page, int dpi)
    {
        var watch = Stopwatch.StartNew();
        SvgPage svg;
        try
        {
            svg = await Task.Run(() => current.RenderSvg(page, dpi), lifetime.Token);
        }
        catch (ObjectDisposedException)
        {
            return true;
        }
        catch (Exception exception)
        {
            Console.WriteLine($"Morph: page {page + 1} could not be written as SVG, so it is painted: {exception.Message}");
            return false;
        }

        var built = watch.Elapsed.TotalMilliseconds;
        if (!svg.Complete)
        {
            Console.WriteLine($"Morph: page {page + 1} is painted, not drawn as SVG: {string.Join(", ", svg.Unsupported)}");
            return false;
        }

        if (MeasurePaint &&
            kind == 0)
        {
            watch.Restart();
            try
            {
                current.RenderPage(page, dpi);
            }
            catch (ObjectDisposedException)
            {
                return true;
            }

            Console.WriteLine($"morph-paint page={page + 1} svg={built:0.0} png={watch.Elapsed.TotalMilliseconds:0.0} dpi={dpi} svg-bytes={svg.Markup.Length}");
        }

        if (stamp != documentId)
        {
            return true;
        }

        var (pictures, lengths) = Pack(svg);
        if (kind == 0)
        {
            await viewer.SetPageSvgAsync(stamp, page, svg.Markup, pictures, lengths, MeasurePaint);
        }
        else
        {
            await viewer.SetThumbnailSvgAsync(stamp, page, svg.Markup, pictures, lengths);
        }

        return true;
    }

    // An SVG page's pictures as one array and their lengths: what crosses to the script cheaply.
    static (byte[] Pictures, int[] Lengths) Pack(SvgPage svg)
    {
        var lengths = new int[svg.Images.Count];
        var pictures = new byte[svg.Images.Sum(_ => _.Length)];
        var offset = 0;
        for (var index = 0; index < lengths.Length; index++)
        {
            var image = svg.Images[index];
            image.CopyTo(pictures, offset);
            lengths[index] = image.Length;
            offset += image.Length;
        }

        return (pictures, lengths);
    }

    /// <summary>Called from JavaScript whenever the view changes: the page in view, the zoom, presentation, the sidebar.</summary>
    [JSInvokable]
    public Task OnViewerState(int page, double viewScale, string mode, bool isPresenting, bool isSidebarOpen) =>
        InvokeAsync(() =>
        {
            currentPage = page;
            pageInput = page.ToString(CultureInfo.InvariantCulture);
            scale = viewScale;
            zoomMode = mode;
            presenting = isPresenting;
            sidebarOpen = isSidebarOpen;
            StateHasChanged();
        });

    /// <summary>
    /// Called from JavaScript, as an arrow key leaves a paragraph across a page or past a header or footer
    /// (leaveEditor in morph-viewer.js), with a point of a page in points: the paragraph it is in, as its
    /// ordinal and its story (<see cref="ReviewPart"/>), or nothing. Opens nothing.
    /// </summary>
    [JSInvokable]
    public async Task<int[]> OnEditProbe(int page, double x, double y)
    {
        int[] found = [];
        await InvokeAsync(() =>
        {
            if (editOpen &&
                Locate(page, x, y, -1, -1, blank: false) is var (paragraph, _, _, _))
            {
                found = [paragraph.Ordinal, (int) paragraph.Part];
            }
        });
        return found;
    }

    /// <summary>Called from JavaScript for Ctrl+F inside the viewer.</summary>
    [JSInvokable]
    public Task OnFindRequested() =>
        InvokeAsync(OpenFindAsync);

    /// <summary>Called from JavaScript for Ctrl+H inside the editor.</summary>
    [JSInvokable]
    public Task OnReplaceRequested() =>
        InvokeAsync(OpenReplaceAsync);

    /// <summary>Called from JavaScript for Ctrl+P inside the viewer.</summary>
    [JSInvokable]
    public Task OnPrintRequested() =>
        InvokeAsync(PrintAsync);

    /// <summary>Called from JavaScript for Ctrl+Shift+8 while editing: Word's Show/Hide ¶.</summary>
    [JSInvokable]
    public Task OnMarksRequested() =>
        InvokeAsync(ToggleMarksAsync);

    // Word's formatting marks, shown over the pages while editing.
    internal bool marksShown;

    internal async Task ToggleMarksAsync()
    {
        if (handle is not { } viewer)
        {
            return;
        }

        marksShown = !marksShown;
        await viewer.SetMarksAsync(marksShown);
        StateHasChanged();
    }

    /// <summary>Called from JavaScript for Ctrl+S inside the viewer.</summary>
    [JSInvokable]
    public Task OnSaveRequested() =>
        InvokeAsync(SaveAsync);

    async Task Call(Func<ViewerHandle, ValueTask> action)
    {
        if (handle is { } viewer &&
            document is not null)
        {
            await action(viewer);
        }
    }

    internal Task ToggleSidebarAsync() =>
        Call(_ => _.ToggleSidebarAsync(!sidebarOpen));

    Task StepAsync(int delta) =>
        Call(_ => _.StepPageAsync(delta));

    internal Task ZoomByAsync(int steps) =>
        Call(_ => _.ZoomByAsync(steps));

    Task RotateAsync() =>
        Call(_ => _.RotateAsync(90));

    Task OnPageInputAsync()
    {
        if (int.TryParse(pageInput, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) &&
            number >= 1 &&
            number <= pageCount)
        {
            return Call(_ => _.GoToPageAsync(number - 1));
        }

        pageInput = currentPage.ToString(CultureInfo.InvariantCulture);

        return Task.CompletedTask;
    }

    Task OnZoomSelectedAsync(ChangeEventArgs args)
    {
        if (args.Value is not string value || value == "custom")
        {
            return Task.CompletedTask;
        }

        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
        {
            return Call(_ => _.SetZoomAsync(number));
        }

        return Call(_ => _.SetZoomAsync(value));
    }

    internal bool SavesInPlace => OnSave.HasDelegate;

    // Save: to where the file came from when the host takes it (OnSave), else a download — which, where
    // Download is not offered (ShowDownload, a WOPI host's DisableExport), Ctrl+S does not make either.
    internal async Task SaveAsync()
    {
        if (!SavesInPlace)
        {
            if (ShowDownload)
            {
                await DownloadAsync();
            }

            return;
        }

        await HandInAsync();
        if (sourceBytes is not { } bytes ||
            saving)
        {
            return;
        }

        saving = true;
        errorMessage = null;
        try
        {
            await OnSave.InvokeAsync(bytes);
            savedBytes = bytes;
            // An edit made while it saved is still to be saved.
            if (ReferenceEquals(sourceBytes, bytes))
            {
                await DocumentSavedAsync();
            }
        }
        catch (Exception exception)
        {
            errorMessage = $"Could not save the file: {exception.Message}";
            issueUrl = null;
        }
        finally
        {
            saving = false;
            // Ctrl+S comes from the script, which renders nothing afterwards.
            StateHasChanged();
        }
    }

    internal async Task DownloadAsync()
    {
        if (!ShowDownload)
        {
            return;
        }

        await HandInAsync();
        if (sourceBytes is not { } bytes ||
            sourceInfo is not { } info)
        {
            return;
        }

        try
        {
            await Interop.DownloadAsync(fileName ?? info.SampleFileName, info.ContentType, bytes);
            // Where the host saves the file, a download is a copy: the file is no more saved for it.
            if (SavesInPlace)
            {
                return;
            }

            savedBytes = bytes;
            await DocumentSavedAsync();
        }
        catch (Exception exception)
        {
            ReportError("Could not download the file", exception);
        }
    }

    // Printing: every page rendered at the print resolution and streamed to the script, which lays them out
    // for print CSS and opens the browser's dialog. Only where Print is offered: Ctrl+P too is refused
    // under ShowPrint false (a WOPI host's DisablePrint).
    internal async Task PrintAsync()
    {
        if (!ShowPrint)
        {
            return;
        }

        await HandInAsync();
        await RefreshPagesAsync();
        if (document is not { } current ||
            handle is not { } viewer ||
            printing)
        {
            return;
        }

        printing = true;
        var cancel = new CancelSource();
        printCancel = cancel;
        BeginBusy("Preparing to print…");
        try
        {
            await viewer.BeginPrintAsync(pageSizes);
            var dpi = PrintResolution();
            for (var index = 0; index < current.PageCount && !cancel.IsCancellationRequested; index++)
            {
                var pageIndex = index;
                progressDetail = $"{index + 1} of {current.PageCount}";
                StateHasChanged();
                await Task.Delay(1, cancel.Token);
                if (VectorPages &&
                    await Task.Run(() => current.RenderSvg(pageIndex, dpi), cancel.Token) is {Complete: true} svg)
                {
                    var (pictures, lengths) = Pack(svg);
                    await viewer.AddPrintPageSvgAsync(pageIndex, svg.Markup, pictures, lengths);
                    continue;
                }

                var png = await Task.Run(() => current.RenderPage(pageIndex, dpi), cancel.Token);
                await viewer.AddPrintPageAsync(pageIndex, png);
            }

            if (cancel.IsCancellationRequested)
            {
                await CancelScriptPrintAsync(viewer);
            }
            else
            {
                EndBusy();
                StateHasChanged();
                await viewer.FinishPrintAsync();
            }
        }
        catch (OperationCanceledException)
        {
            await CancelScriptPrintAsync(viewer);
        }
        catch (JSDisconnectedException)
        {
            // The page is gone.
        }
        catch (Exception exception)
        {
            ReportError("Could not print the document", exception);
            await CancelScriptPrintAsync(viewer);
        }
        finally
        {
            printing = false;
            printCancel = null;
            EndBusy();
            if (!disposed)
            {
                StateHasChanged();
                StartRenderLoop();
            }
        }
    }

    int PrintResolution()
    {
        var area = 0d;
        for (var index = 0; index < pageSizes.Length; index += 2)
        {
            area += pageSizes[index] * pageSizes[index + 1];
        }

        var budget = (int) Math.Floor(72 * Math.Sqrt(maxPrintPixels / Math.Max(area, 1)));
        return Math.Clamp(Math.Min(PrintDpi, budget), 36, Math.Max(36, PrintDpi));
    }

    void CancelPrint() =>
        printCancel?.Cancel();

    // Tears down the script's print container. Once the component is disposed the controller has already
    // done that itself, and its handle is no longer callable.
    async Task CancelScriptPrintAsync(ViewerHandle viewer)
    {
        if (disposed)
        {
            return;
        }

        try
        {
            await viewer.CancelPrintAsync();
        }
        catch (JSDisconnectedException)
        {
            // The page is gone.
        }
    }

    // Find

    internal Task ToggleFindAsync()
    {
        if (findOpen)
        {
            return CloseFindAsync();
        }

        return OpenFindAsync();
    }

    Task OpenFindAsync()
    {
        if (!HasDocument)
        {
            return Task.CompletedTask;
        }

        var wasOpen = findOpen;
        findOpen = true;
        focusFind = true;
        StateHasChanged();
        if (!wasOpen &&
            !string.IsNullOrWhiteSpace(findQuery))
        {
            return RunSearchAsync();
        }

        return Task.CompletedTask;
    }

    // The match the reader was on stays selected on the pages, as Word leaves the text it found, and the
    // keys are the pages' again: what is typed replaces it. With none, the reader goes back to where they
    // were when the bar opened, rather than being left with the focus nowhere.
    async Task CloseFindAsync()
    {
        TextMatch? found = currentMatch >= 0 && currentMatch < matches.Count ? matches[currentMatch] : null;
        await CloseFindBarAsync();
        if (handle is not { } viewer)
        {
            return;
        }

        if (found is { } match)
        {
            await viewer.SelectTextAsync(match.Page, match.Start, match.Page, match.Start + match.Length);
            return;
        }

        await ReturnToDocumentAsync();
    }

    async Task CloseFindBarAsync()
    {
        findOpen = false;
        replaceOpen = false;
        replaceNote = null;
        searchDelay?.Cancel();
        searchPending = false;
        matches = [];
        currentMatch = -1;
        if (handle is { } viewer)
        {
            await viewer.ClearFindAsync();
        }
    }

    void OnFindInput(ChangeEventArgs args)
    {
        findQuery = args.Value as string ?? "";
        searchDelay?.Cancel();
        var delay = new CancelSource();
        searchDelay = delay;
        searchPending = true;
        _ = SearchAfterDelayAsync(delay.Token);
    }

    // Search as the user types, once they pause.
    async Task SearchAfterDelayAsync(Cancel cancel)
    {
        try
        {
            await Task.Delay(200, cancel);
        }
        catch (OperationCanceledException)
        {
            return;
        }

        await InvokeAsync(RunSearchAsync);
    }

    async Task RunSearchAsync()
    {
        searchPending = false;
        if (search is null ||
            handle is not { } viewer)
        {
            return;
        }

        matches = search.Find(findQuery, matchCase);
        currentMatch = matches.Count == 0 ? -1 : FirstMatchFrom(currentPage - 1);
        await PushFindAsync(viewer);
        StateHasChanged();
    }

    int FirstMatchFrom(int pageIndex)
    {
        for (var index = 0; index < matches.Count; index++)
        {
            if (matches[index].Page >= pageIndex)
            {
                return index;
            }
        }

        return 0;
    }

    async Task StepMatchAsync(int delta)
    {
        if (matches.Count == 0 ||
            handle is not { } viewer)
        {
            return;
        }

        currentMatch = (currentMatch + delta + matches.Count) % matches.Count;
        await PushFindAsync(viewer);
    }

    ValueTask PushFindAsync(ViewerHandle viewer)
    {
        var triples = new int[matches.Count * 3];
        for (var index = 0; index < matches.Count; index++)
        {
            var match = matches[index];
            triples[3 * index] = match.Page;
            triples[3 * index + 1] = match.Start;
            triples[3 * index + 2] = match.Length;
        }

        return viewer.SetFindResultsAsync(documentId, triples, currentMatch);
    }

    Task OnFindKeyDownAsync(KeyboardEventArgs args)
    {
        switch (args.Key)
        {
            case "Enter":
                if (searchPending || matches.Count == 0)
                {
                    searchDelay?.Cancel();
                    return RunSearchAsync();
                }

                return StepMatchAsync(args.ShiftKey ? -1 : 1);

            case "Escape":
                return CloseFindAsync();
        }

        return Task.CompletedTask;
    }

    Task OnMatchCaseAsync(ChangeEventArgs args)
    {
        matchCase = args.Value is true;
        return RunSearchAsync();
    }

    internal void BeginBusy(string label)
    {
        busy = true;
        progressLabel = label;
        progressDetail = null;
        StateHasChanged();
    }

    void EndBusy()
    {
        busy = false;
        progressLabel = null;
        progressDetail = null;
    }

    void ReportError(string action, Exception exception)
    {
        errorMessage = $"{action}: {exception.Message}";
        issueUrl = ShowIssueLink ? IssueLauncher.ForException(action, exception, MorphInfo.Environment(userAgent)) : null;
    }

    /// <summary>Releases the document, the script's controller and the images it holds.</summary>
    public async ValueTask DisposeAsync()
    {
        disposed = true;
        await lifetime.CancelAsync();
        renderQueue = [];
        searchDelay?.Cancel();
        printCancel?.Cancel();
        attached.TrySetCanceled();
        if (handle is { } viewer)
        {
            await viewer.DisposeAsync();
        }

        selfReference?.Dispose();
        document?.Dispose();
        document = null;
        if (sourceBytes is { } bytes)
        {
            DocumentReading.Release(bytes);
        }
    }

    // Pictures: the floating pictures of every page, eight numbers each — page, x, y, width, height,
    // paragraph, place, and 1 for one behind the text (PagedDocument.Pictures).
    sealed record OpenedDocument(
        PagedDocument Document,
        double[] Sizes,
        DocumentReview Review,
        ReviewMap Map,
        DocumentOutline Outline,
        EditMap Edits,
        double[] Pictures);
}
