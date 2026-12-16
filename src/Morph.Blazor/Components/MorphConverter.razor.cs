namespace Morph;

/// <summary>
/// A complete in-browser Office converter: choose a Word, Excel or PowerPoint file (or one of the bundled
/// samples), see every page rendered as a live preview, pick an output format, and download it. Nothing
/// leaves the device — the whole conversion runs in WebAssembly.
///
/// The host app needs three things: <c>builder.Services.AddMorph()</c>, a base-addressed
/// <see cref="HttpClient"/> (the Blazor WebAssembly template registers one), and a link to
/// <see cref="MorphAssets.StyleSheet"/>. Everything else — the fonts, the samples, the JavaScript —
/// ships with the package as static web assets.
/// </summary>
public partial class MorphConverter : IDisposable
{
    // The preview is a fixed-size thumbnail render; the PNG download uses the user-chosen resolution
    // instead (see ImageSettings.Dpi). Kept low so uploading a long document paints quickly.
    /// <summary>Resolution the on-screen page preview renders at. The PNG download uses the user's choice.</summary>
    [Parameter]
    public int PreviewDpi { get; set; } = 110;

    /// <summary>Largest file the upload will read, in bytes.</summary>
    [Parameter]
    public long MaxFileSize { get; set; } = 25 * 1024 * 1024;

    /// <summary>Whether to offer the bundled sample document, workbook and deck.</summary>
    [Parameter]
    public bool ShowSamples { get; set; } = true;

    /// <summary>
    /// Whether a wide viewport may show the converted output beside the page preview. Turning it off
    /// also stops the conversion that feeds it, so nothing is computed for a pane that never shows.
    /// </summary>
    [Parameter]
    public bool ShowResultPane { get; set; } = true;

    // Below this viewport width the result pane never renders (and the conversion feeding it never
    // runs); must match the stylesheet breakpoint that lays the two panes side by side.
    /// <summary>Viewport width, in CSS pixels, at or above which the result pane may show.</summary>
    [Parameter]
    public int ResultPaneMinWidth { get; set; } = 1200;

    /// <summary>
    /// The output formats to offer. Defaults to every format the app can write, which PDF is one of once
    /// the Morph.Blazor.Pdf package adds it (<see cref="ConversionService.WritableFormats"/>).
    /// </summary>
    [Parameter]
    public IReadOnlyList<FormatInfo> Formats { get; set; } = ConversionService.WritableFormats;

    /// <summary>The format selected when the converter first renders.</summary>
    [Parameter]
    public OutputFormat InitialTarget { get; set; } = OutputFormat.Png;

    /// <summary>
    /// Whether an unexpected failure offers a pre-filled GitHub issue link against the Morph repository.
    /// Turn it off in an app whose users shouldn't be pointed at Morph's issue tracker.
    /// </summary>
    [Parameter]
    public bool ShowIssueLink { get; set; } = true;

    /// <summary>Extra CSS classes for the root element, alongside the <c>converter</c> class.</summary>
    [Parameter]
    public string? Class { get; set; }

    /// <summary>Any other attribute, splatted onto the root element.</summary>
    [Parameter(CaptureUnmatchedValues = true)]
    public IReadOnlyDictionary<string, object>? AdditionalAttributes { get; set; }

    string? sourceName;
    InputFormatInfo? sourceInfo;
    byte[]? sourceBytes;
    int pageCount;
    List<string>? previewPages;
    List<PageTextLayer>? previewLayers;
    string? errorMessage;
    string? issueUrl;
    string? userAgent;
    OutputFormat target;
    readonly ImageSettings image = new();
    bool isBusy;
    bool isRendering;
    bool isConvertingResult;
    bool wideViewport;
    string? progressLabel;
    string? progressDetail;
    ResultPreview? result;
    readonly Dictionary<OutputFormat, ResultPreview> resultCache = new();
    DotNetObjectReference<MorphConverter>? selfReference;
    InputFile? sourceInput;

    // The work done for the loaded source: cancelled when another source replaces it and when the
    // component goes, so a server-hosted converter stops rendering for a file nobody will see. (On the
    // single-threaded WebAssembly runtime a render holds the thread, so it cannot be cancelled midway;
    // the preview's pages still to render, and a conversion queued behind them, are.)
    CancelSource work = new();

    // A PNG save's own, which its Cancel button asks for, linked to the work's (Save). Only that save is
    // offered one: it paints a page at a time, handing the thread back between pages, where a click is
    // heard; the other formats are written in one piece. Null while no such save is running.
    CancelSource? saveCancel;

    FormatInfo? TargetInfo => ConversionService.Find(target);

    string RootClass
    {
        get
        {
            if (Class is {Length: > 0} extra)
            {
                return $"converter {extra}";
            }

            return "converter";
        }
    }

    // The formats offered, as the upload box names them: "PNG, HTML, Markdown or plain text".
    string FormatNames
    {
        get
        {
            var names = Formats.Select(NameOf).ToList();
            if (names.Count < 2)
            {
                return string.Concat(names);
            }

            return $"{string.Join(", ", names.SkipLast(1))} or {names[^1]}";
        }
    }

    static string NameOf(FormatInfo info) =>
        info.Format switch
        {
            OutputFormat.Png => "PNG",
            OutputFormat.Text => "plain text",
            _ => info.DisplayName,
        };

    bool ResultPaneVisible => ShowResultPane &&
                              wideViewport &&
                              target != OutputFormat.Png;

    protected override void OnInitialized() =>
        target = InitialTarget;

    protected override async Task OnInitializedAsync()
    {
        // Warm the fonts while the user is still choosing a file: no render can start without them, and
        // fetching them here means the first upload doesn't wait on ~940KB. Deliberately not awaited —
        // nothing on this path needs them yet, and the EnsureAsync each render awaits joins this same
        // download (and surfaces the error if it failed).
        _ = WarmFontsAsync();

        userAgent = await Interop.UserAgentAsync();
    }

    // Where the renders' fonts come from: the bundled faces FontStore writes into the browser's
    // filesystem. The tests hand in a directory of their own, FontStore's existing only in the browser.
    internal Func<Task<string>>? fonts;

    Task<string> FontsAsync()
    {
        if (fonts is { } own)
        {
            return own();
        }

        return FontStore.EnsureAsync(Http);
    }

    async Task WarmFontsAsync()
    {
        try
        {
            await FontStore.EnsureAsync(Http);
        }
        catch
        {
            // Swallowed on purpose: a failure here has no UI to report to and must not fault an
            // unobserved task. The render path retries and reports it against the action that needed it.
        }
    }

    protected override async Task OnAfterRenderAsync(bool firstRender)
    {
        if (!firstRender)
        {
            return;
        }

        // A file dropped anywhere on the converter goes through the upload box's input, as if picked.
        if (sourceInput?.Element is { } input)
        {
            await Interop.AcceptConverterDropsAsync(input);
        }

        if (!ShowResultPane)
        {
            return;
        }

        // Watch the viewport against the side-by-side breakpoint; the callback fires on every crossing.
        selfReference = DotNetObjectReference.Create(this);
        wideViewport = await Interop.WatchWideAsync(selfReference, ResultPaneMinWidth);
    }

    /// <summary>Called from JavaScript when the viewport crosses <see cref="ResultPaneMinWidth"/>.</summary>
    [JSInvokable]
    public Task OnViewportWideChanged(bool wide) =>
        InvokeAsync(async () =>
        {
            wideViewport = wide;
            // Widening may reveal the pane for a target selected while narrow, never yet converted.
            await EnsureResultPreviewAsync();
            StateHasChanged();
        });

    // Switches the visible phase and repaints. The conversion that follows is wrapped in Task.Run, which
    // yields once so this busy state paints before the (single-threaded) compute begins.
    void BeginPhase(string label, string? detail = null)
    {
        progressLabel = label;
        progressDetail = detail;
        isBusy = true;
        StateHasChanged();
    }

    async Task OnFileSelected(InputFileChangeEventArgs args)
    {
        await ResetAsync();
        var cancel = work.Token;

        var file = args.File;
        sourceName = file.Name;

        // Extension is the only reliable signal: the browser's reported MIME type varies by OS and is
        // frequently empty for Office files.
        if (ConversionService.Detect(file.Name) is not { } detected)
        {
            // User error rather than a bug, so no "report an issue" prompt.
            errorMessage = $"Can't read '{file.Name}'. Upload a Word .docx, Excel .xlsx or PowerPoint .pptx file.";
            sourceName = null;
            return;
        }

        sourceInfo = detected;

        try
        {
            BeginPhase($"Reading {detected.DisplayName}…");
            await using var stream = file.OpenReadStream(MaxFileSize);
            using var memory = new MemoryStream();
            await stream.CopyToAsync(memory, cancel);
            sourceBytes = memory.ToArray();

            await RenderPreviewAsync();
            await EnsureResultPreviewAsync();
        }
        catch (OperationCanceledException) when (cancel.IsCancellationRequested)
        {
            // Replaced by another source, whose state is not this load's to touch.
        }
        catch (Exception exception)
        {
            ReportError($"Could not read the {detected.DisplayName}", exception);
            sourceBytes = null;
        }
        finally
        {
            if (!cancel.IsCancellationRequested)
            {
                isBusy = false;
            }
        }
    }

    // Loads the sample bundled with this package as a static web asset, then reuses the same read/render
    // pipeline as an uploaded file.
    async Task LoadSample(InputFormatInfo info)
    {
        await ResetAsync();
        var cancel = work.Token;
        sourceInfo = info;
        sourceName = info.SampleFileName;

        try
        {
            BeginPhase($"Downloading sample {info.DisplayName}…");
            sourceBytes = await Http.GetByteArrayAsync(info.SampleAsset, cancel);

            await RenderPreviewAsync();
            await EnsureResultPreviewAsync();
        }
        catch (OperationCanceledException)
            when (cancel.IsCancellationRequested)
        {
            // Replaced by another source, whose state is not this load's to touch.
        }
        catch (Exception exception)
        {
            ReportError($"Could not load the sample {info.DisplayName}", exception);
            sourceBytes = null;
        }
        finally
        {
            if (!cancel.IsCancellationRequested)
            {
                isBusy = false;
            }
        }
    }

    // Rendering to page images is CPU-bound, and on the single-threaded WebAssembly runtime it holds the
    // thread the browser paints on. So the source is parsed and laid out once, then each page renders in
    // its own Task.Run: awaiting it hands the thread back, so the browser paints the page just added (and
    // answers input) before the next starts. Rendering every page in one call held the thread for the
    // whole document — ~11s for a 13-slide deck, long enough for the browser to offer to stop the page.
    async Task RenderPreviewAsync()
    {
        if (sourceBytes is not { } bytes ||
            sourceInfo is not { } info)
        {
            previewPages = null;
            previewLayers = null;
            return;
        }

        isRendering = true;
        BeginPhase("Rendering preview…");
        var cancel = work.Token;
        try
        {
            // Rendering needs the bundled fonts materialised into the in-memory filesystem first.
            var fontDirectory = await FontsAsync();
            var dpi = PreviewDpi;
            using var document = await Task.Run(() => PagedDocument.Open(bytes, info.Format, fontDirectory, cancel: cancel), cancel);
            cancel.ThrowIfCancellationRequested();
            pageCount = document.PageCount;
            var pages = new List<string>(pageCount);
            var layers = new List<PageTextLayer>(pageCount);
            previewPages = pages;
            previewLayers = layers;
            for (var index = 0; index < pageCount; index++)
            {
                var page = index;
                var (url, layer) = await Task.Run(() => RenderPreviewPage(document, page, dpi), cancel);
                // A replacing source resets this state while the page renders; it is no longer ours.
                cancel.ThrowIfCancellationRequested();
                pages.Add(url);
                layers.Add(layer);
                StateHasChanged();
            }

            progressDetail = null;
        }
        finally
        {
            // A cancelled render's state was already reset for the source that replaced it.
            if (!cancel.IsCancellationRequested)
            {
                isBusy = false;
                isRendering = false;
            }
        }
    }

    // Each page comes with its selectable text, from the same single layout pass the images are painted
    // from, so the overlay sits exactly on the drawn text.
    static (string Url, PageTextLayer Layer) RenderPreviewPage(PagedDocument document, int index, int dpi) =>
        ($"data:image/png;base64,{Convert.ToBase64String(document.RenderPage(index, dpi))}", document.TextLayer(index));

    Task OnTargetChanged(OutputFormat format)
    {
        target = format;
        // The pane must not keep showing the previous format while (or if) the new one converts.
        result = null;
        return EnsureResultPreviewAsync();
    }

    // Converts the loaded source to the selected format for the result pane. Skipped when the pane
    // can't show: no source, PNG selected (the page preview already is the PNG), or a narrow viewport
    // (the pane never renders there, so converting would be wasted work). Results are cached per format
    // for the life of the source, so flipping between formats re-shows instantly.
    async Task EnsureResultPreviewAsync()
    {
        // The selection can move on while a conversion runs (the dropdown stays enabled), so loop:
        // each pass re-reads the current target and converts it, until the finished result matches
        // the still-selected format.
        while (true)
        {
            if (sourceBytes is not { } bytes ||
                sourceInfo is not { } source ||
                !ResultPaneVisible ||
                isBusy ||
                TargetInfo is not { } info)
            {
                return;
            }

            if (resultCache.TryGetValue(info.Format, out var cached))
            {
                result = cached;
                return;
            }

            isConvertingResult = true;
            BeginPhase($"Converting to {info.DisplayName}…");
            var cancel = work.Token;
            try
            {
                var fontDirectory = await FontsAsync();
                var payload = await Task.Run(() => ConversionService.BuildDownload(bytes, source.Format, info.Format, image, fontDirectory, cancel), cancel);
                var converted = await BuildResultPreviewAsync(info.Format, payload);

                // The awaits above can interleave with a new upload (the file input stays active); a result
                // for the replaced source must not be cached or shown against the new one.
                if (!ReferenceEquals(sourceBytes, bytes))
                {
                    await RevokeAsync(converted);
                    return;
                }

                resultCache[info.Format] = converted;
                if (target == info.Format)
                {
                    result = converted;
                }
            }
            catch (OperationCanceledException)
                when (cancel.IsCancellationRequested)
            {
                return;
            }
            catch (Exception exception)
            {
                ReportError($"Could not convert to {info.DisplayName}", exception);
            }
            finally
            {
                isBusy = false;
                isConvertingResult = false;
            }

            // If the target is still this format we're done; otherwise it moved mid-conversion — loop
            // to catch up to the new selection.
            if (target == info.Format)
            {
                return;
            }
        }
    }

    // Markdown and plain text show inline; PDF and HTML load into an <iframe> via a blob URL — the
    // browser's PDF viewer needs a real URL, and an HTML result needs a document of its own.
    async Task<ResultPreview> BuildResultPreviewAsync(OutputFormat format, DownloadPayload payload)
    {
        if (format is OutputFormat.Markdown or OutputFormat.Text)
        {
            var text = Encoding.UTF8.GetString(payload.Bytes);
            var imagesElided = false;
            if (format == OutputFormat.Markdown)
            {
                // Embedded images are megabytes of base64 that would drown the pane; the download
                // still gets the full bytes. The caption notes the swap when it happens.
                imagesElided = MarkdownPreview.HasElidableImages(text);
                text = MarkdownPreview.ElideImages(text);
            }

            return new(payload.Bytes, text, null, imagesElided);
        }

        var url = await Interop.CreateObjectUrlAsync(payload.ContentType, payload.Bytes);
        return new(payload.Bytes, null, url, false);
    }

    Task RevokeAsync(ResultPreview preview)
    {
        if (preview.Url is { } url)
        {
            return Interop.RevokeObjectUrlAsync(url);
        }

        return Task.CompletedTask;
    }

    async Task Save()
    {
        if (sourceBytes is not { } bytes ||
            sourceInfo is not { } source)
        {
            return;
        }

        var info = TargetInfo;
        if (info is null)
        {
            return;
        }

        var replaced = work.Token;
        using var saving = CancelSource.CreateLinkedTokenSource(replaced);
        var cached = resultCache.GetValueOrDefault(info.Format);
        if (info.Format == OutputFormat.Png &&
            cached == null)
        {
            saveCancel = saving;
        }

        BeginPhase(target == OutputFormat.Png ? "Rendering image…" : $"Converting to {info.DisplayName}…");
        var cancel = saving.Token;
        try
        {
            DownloadPayload payload;
            if (cached != null)
            {
                // The result pane already produced exactly these bytes; don't convert twice.
                payload = new(cached.Bytes, info.Extension, info.ContentType);
            }
            else
            {
                // Every format resolves fonts against the bundled Aptos faces, materialised into the
                // in-memory filesystem here — the text ones because a workbook's column widths are a
                // multiple of its body font's widest digit.
                var fontDirectory = await FontsAsync();
                if (info.Format == OutputFormat.Png)
                {
                    payload = await RenderPngAsync(bytes, source, fontDirectory, cancel);
                }
                else
                {
                    payload = await Task.Run(() => ConversionService.BuildDownload(bytes, source.Format, info.Format, image, fontDirectory, cancel), cancel);
                }
            }

            var baseName = Path.GetFileNameWithoutExtension(sourceName) ?? "document";
            await Interop.DownloadAsync($"{baseName}{payload.Extension}", payload.ContentType, payload.Bytes);
        }
        catch (OperationCanceledException)
            when (cancel.IsCancellationRequested)
        {
            // Cancelled, the source replaced, or the component gone, before the download was ready.
        }
        catch (Exception exception)
        {
            ReportError($"Could not convert to {info.DisplayName}", exception);
        }
        finally
        {
            if (ReferenceEquals(saveCancel, saving))
            {
                saveCancel = null;
            }

            // A save ended by a new source had its state reset for that source already.
            if (!replaced.IsCancellationRequested)
            {
                isBusy = false;
            }
        }
    }

    // The PNG save's Cancel: heard once the page being painted is done.
    void CancelSave() =>
        saveCancel?.Cancel();

    // The PNG save paints a page at a time for the same reason the preview does (RenderPreviewAsync):
    // at the save's resolution a 13-slide deck held the thread for longer than the preview ever did.
    // The count under the button moves with each page.
    async Task<DownloadPayload> RenderPngAsync(byte[] bytes, InputFormatInfo source, string fontDirectory, Cancel cancel)
    {
        using var run = await Task.Run(() => ConversionService.StartPngPages(bytes, source.Format, image, fontDirectory, cancel), cancel);
        cancel.ThrowIfCancellationRequested();
        var pages = new List<byte[]>(run.Count);
        for (var index = 0; index < run.Count; index++)
        {
            progressDetail = $"{source.PageNoun} {index + 1} of {run.Count}";
            StateHasChanged();
            var page = index;
            pages.Add(await Task.Run(() => run.Paint(page), cancel));
            cancel.ThrowIfCancellationRequested();
        }

        return ConversionService.PngDownload(pages);
    }

    void ReportError(string action, Exception exception)
    {
        errorMessage = $"{action}: {exception.Message}";
        issueUrl = ShowIssueLink ? IssueLauncher.ForException(action, exception, MorphInfo.Environment(userAgent)) : null;
    }

    async Task ResetAsync()
    {
        await work.CancelAsync();
        work.Dispose();
        work = new();
        saveCancel = null;

        errorMessage = null;
        issueUrl = null;
        sourceName = null;
        sourceInfo = null;
        sourceBytes = null;
        pageCount = 0;
        previewPages = null;
        previewLayers = null;
        isBusy = false;
        isRendering = false;
        isConvertingResult = false;
        progressLabel = null;
        progressDetail = null;
        result = null;
        foreach (var preview in resultCache.Values)
        {
            await RevokeAsync(preview);
        }

        resultCache.Clear();
    }

    /// <summary>
    /// Stops any conversion still running for the loaded source, and releases the reference JavaScript
    /// holds for the viewport watcher.
    /// </summary>
    public void Dispose()
    {
        work.Cancel();
        work.Dispose();
        selfReference?.Dispose();
    }

    // One converted output, ready for the result pane: the exact bytes a download would produce, plus
    // either the text to show inline (Markdown, plain text) or the blob URL an <iframe> loads (PDF, HTML).
    sealed record ResultPreview(byte[] Bytes, string? Text, string? Url, bool ImagesElided);
}
