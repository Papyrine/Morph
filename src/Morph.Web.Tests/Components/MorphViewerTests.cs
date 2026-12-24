// The document viewer. The page column and the zoom are the script's (morph-viewer.js); these tests pin the
// half .NET owns — opening a file, the toolbar, find, printing and download — through the calls it makes
// on the script's controller.

public class MorphViewerTests : BunitTestContext
{
    readonly BunitJSModuleInterop controller;

    public MorphViewerTests()
    {
        JSInterop.Mode = JSRuntimeMode.Loose;
        controller = SetupViewerController();
    }

    async Task<IRenderedComponent<MorphViewer>> OpenSample(Action<ComponentParameterCollectionBuilder<MorphViewer>>? parameters = null)
    {
        var cut = Render(parameters ?? (_ =>
        {
        }));
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.DocxBytes, "minutes.docx", Sample.FontDirectory));
        return cut;
    }

    [Test]
    public Task LayoutStructure()
    {
        var cut = Render<MorphViewer>();

        return Verify(cut);
    }

    [Test]
    public async Task EmptyViewer_OffersOpen_AndNoSamplesByDefault()
    {
        var cut = Render<MorphViewer>();

        await Assert.That(cut.Find(".viewer-empty-title").TextContent).IsEqualTo("Open a Word, Excel or PowerPoint file");
        await Assert.That(cut.FindAll(".viewer-open input[type=file]").Count).IsEqualTo(1);
        await Assert.That(cut.FindAll(".sample-btn")).IsEmpty();
        // Nothing to act on yet.
        await Assert.That(cut.Find("button[aria-label=Print]").HasAttribute("disabled")).IsTrue();
    }

    [Test]
    public async Task ShowSamples_OffersOneSamplePerFormat()
    {
        var cut = Render<MorphViewer>(_ => _.Add(_ => _.ShowSamples, true));

        await Assert.That(cut.FindAll(".sample-btn").Count).IsEqualTo(ConversionService.ReadableFormats.Count);
    }

    [Test]
    public async Task ShowFlags_DropTheirButtons()
    {
        var cut = Render<MorphViewer>(_ => _
            .Add(_ => _.ShowOpenFile, false)
            .Add(_ => _.ShowPrint, false)
            .Add(_ => _.ShowDownload, false));

        await Assert.That(cut.FindAll(".viewer-open")).IsEmpty();
        await Assert.That(cut.FindAll("button[aria-label=Print]")).IsEmpty();
        await Assert.That(cut.FindAll("button[aria-label='Save a copy']")).IsEmpty();
        await Assert.That(cut.FindAll(".viewer-empty-open")).IsEmpty();
    }

    // Opening parses and lays out once, then hands the script every page's size and text layer; the
    // images follow on demand.
    [Test]
    public async Task Open_LoadsEveryPageIntoTheScript()
    {
        var cut = await OpenSample();

        var load = controller.Invocations["load"].Single();
        var sizes = (double[]) load.Arguments[1]!;
        await Assert.That(sizes.SequenceEqual([612d, 792, 612, 792])).IsTrue();
        await Assert.That(load.Arguments[2]).IsEqualTo(0);
        await Assert.That(load.Arguments[3]).IsEqualTo("auto");
        await Assert.That(load.Arguments[4]).IsEqualTo("page");

        // A page's text is asked for when the script comes to it, of the document it is showing.
        var documentId = (int) load.Arguments[0]!;
        await Assert.That(cut.Instance.OnTextLayer(documentId, 1)).IsNotNull();
        await Assert.That(cut.Instance.OnTextLayer(documentId, 2)).IsNull();
        await Assert.That(cut.Instance.OnTextLayer(documentId - 1, 0)).IsNull();
        await Assert.That(cut.Find(".viewer-page-count").TextContent).IsEqualTo("of 2");
        await Assert.That(cut.Find(".viewer-title").TextContent).IsEqualTo("minutes.docx");
        await Assert.That(cut.FindAll(".viewer-empty")).IsEmpty();
    }

    [Test]
    public async Task InitialZoomAndPage_ReachTheScript()
    {
        await OpenSample(_ => _
            .Add(_ => _.InitialZoom, ViewerZoom.PageFit)
            .Add(_ => _.InitialPage, 2));

        var load = controller.Invocations["load"].Single();
        await Assert.That(load.Arguments[2]).IsEqualTo(1);
        await Assert.That(load.Arguments[3]).IsEqualTo("page-fit");
    }

    // A deck's pages are slides, in the labels too.
    [Test]
    public async Task Deck_CallsItsPagesSlides()
    {
        var cut = Render<MorphViewer>();
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.PptxBytes, "deck.pptx", Sample.FontDirectory));

        await Assert.That(controller.Invocations["load"].Single().Arguments[4]).IsEqualTo("slide");
        await Assert.That(cut.Find(".viewer-page-input").GetAttribute("aria-label")).IsEqualTo("Slide number");
    }

    [Test]
    public async Task ViewerState_UpdatesTheToolbar()
    {
        var cut = await OpenSample();

        await cut.InvokeAsync(() => cut.Instance.OnViewerState(2, 1.5, "custom", false, true));

        await Assert.That(cut.Find(".viewer-page-input").GetAttribute("value")).IsEqualTo("2");
        await Assert.That(cut.Find(".viewer-zoom").GetAttribute("value")).IsEqualTo("1.5");
        await Assert.That(cut.Find("button[aria-label='Toggle sidebar']").GetAttribute("aria-pressed")).IsEqualTo("true");
        await Assert.That(cut.Find("button[aria-label='Next page']").HasAttribute("disabled")).IsTrue();
    }

    // A zoom that matches no preset shows as its percentage.
    [Test]
    public async Task CustomZoom_ShowsItsPercentage()
    {
        var cut = await OpenSample();

        await cut.InvokeAsync(() => cut.Instance.OnViewerState(1, 1.37, "custom", false, false));

        var selected = cut.Find(".viewer-zoom option[value=custom]");
        await Assert.That(selected.TextContent).IsEqualTo("137%");
    }

    [Test]
    public async Task ToolbarButtons_DriveTheScript()
    {
        var cut = await OpenSample();

        await cut.Find("button[aria-label='Next page']").ClickAsync(new());
        await cut.Find("button[aria-label='Zoom in']").ClickAsync(new());
        await cut.Find("button[aria-label='Rotate clockwise']").ClickAsync(new());
        await cut.Find("button[aria-label='Toggle sidebar']").ClickAsync(new());
        await cut.Find(".viewer-zoom").ChangeAsync(new()
        {
            Value = "page-fit"
        });
        await cut.Find(".viewer-zoom").ChangeAsync(new()
        {
            Value = "2"
        });

        await Assert.That(controller.Invocations["stepPage"].Single().Arguments[0]).IsEqualTo(1);
        await Assert.That(controller.Invocations["zoomBy"].Single().Arguments[0]).IsEqualTo(1);
        await Assert.That(controller.Invocations["rotate"].Single().Arguments[0]).IsEqualTo(90);
        await Assert.That((bool) controller.Invocations["toggleSidebar"].Single().Arguments[0]!).IsTrue();
        var zooms = controller.Invocations["setZoom"].Select(_ => _.Arguments[0]).ToList();
        await Assert.That(zooms[0]).IsEqualTo("page-fit");
        await Assert.That(zooms[1]).IsEqualTo(2d);
    }

    [Test]
    public async Task PageInput_GoesToThePage_OrResetsWhenInvalid()
    {
        var cut = await OpenSample();

        await cut.Find(".viewer-page-input").ChangeAsync(new()
        {
            Value = "2"
        });
        await Assert.That(controller.Invocations["goToPage"].Single().Arguments[0]).IsEqualTo(1);

        await cut.Find(".viewer-page-input").ChangeAsync(new()
        {
            Value = "99"
        });
        await Assert.That(controller.Invocations["goToPage"].Count).IsEqualTo(1);
        await Assert.That(cut.Find(".viewer-page-input").GetAttribute("value")).IsEqualTo("1");
    }

    // Find searches the pages' text in .NET and sends the script (page, start, length) triples to paint.
    [Test]
    public async Task Find_SendsMatchTriplesAndCounts()
    {
        var cut = await OpenSample();

        await cut.Find("button[aria-label='Find in document']").ClickAsync(new());
        await cut.Find(".viewer-find-input").InputAsync(new()
        {
            Value = "the new Secretary"
        });

        await cut.WaitForStateAsync(() => cut.Find(".viewer-find-status").TextContent == "1 of 2", TimeSpan.FromSeconds(10));
        var sent = controller.Invocations["setFindResults"][^1];
        var triples = (int[]) sent.Arguments[1]!;
        await Assert.That(triples.Length).IsEqualTo(6);
        await Assert.That(sent.Arguments[2]).IsEqualTo(0);

        await cut.Find(".viewer-find-input").KeyDownAsync(new KeyboardEventArgs
        {
            Key = "Enter"
        });
        await Assert.That(controller.Invocations["setFindResults"][^1].Arguments[2]).IsEqualTo(1);
        await Assert.That(cut.Find(".viewer-find-status").TextContent).IsEqualTo("2 of 2");

        await cut.Find(".viewer-find-input").KeyDownAsync(new KeyboardEventArgs
        {
            Key = "Escape"
        });
        await Assert.That(cut.FindAll(".viewer-findbar")).IsEmpty();
        controller.VerifyInvoke("clearFind");
    }

    [Test]
    public async Task Find_WithNoMatch_SaysSo()
    {
        var cut = await OpenSample();

        await cut.InvokeAsync(() => cut.Instance.OnFindRequested());
        await cut.Find(".viewer-find-input").InputAsync(new()
        {
            Value = "zebra crossing"
        });

        await cut.WaitForStateAsync(() => cut.Find(".viewer-find-status").TextContent == "No results", TimeSpan.FromSeconds(10));
    }

    // Print renders every page at the print resolution and streams it to the script, then opens the dialog.
    [Test]
    public async Task Print_StreamsEveryPage_ThenOpensTheDialog()
    {
        var cut = await OpenSample(_ => _.Add(_ => _.VectorPages, false));

        await cut.Find("button[aria-label=Print]").ClickAsync(new());

        controller.VerifyInvoke("beginPrint");
        await Assert.That(controller.Invocations["addPrintPage"].Count).IsEqualTo(2);
        var page = (byte[]) controller.Invocations["addPrintPage"][0].Arguments[1]!;
        // PNG IHDR width, big-endian at offset 16: a US Letter page at 150 DPI.
        await Assert.That((page[16] << 24) | (page[17] << 16) | (page[18] << 8) | page[19]).IsEqualTo(1275);
        controller.VerifyInvoke("finishPrint");
        await Assert.That(cut.FindAll(".viewer-overlay")).IsEmpty();
    }

    // Pages drawn as SVG print as SVG: each page's markup streams to the script in place of a picture.
    [Test]
    public async Task Print_StreamsEveryPageAsSvg()
    {
        var cut = await OpenSample();

        await cut.Find("button[aria-label=Print]").ClickAsync(new());

        controller.VerifyInvoke("beginPrint");
        await Assert.That(controller.Invocations["addPrintPageSvg"].Count).IsEqualTo(2);
        await Assert.That(controller.Invocations["addPrintPage"].Count).IsEqualTo(0);
        var markup = (string) controller.Invocations["addPrintPageSvg"][0].Arguments[1]!;
        await Assert.That(markup).StartsWith("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 612 792\"");
        controller.VerifyInvoke("finishPrint");
    }

    // The script asks for pages as (kind, page, dpi) triples; each is drawn as SVG and pushed back, a page
    // and a thumbnail alike.
    [Test]
    public async Task RenderQueue_PushesEachRequestedPageAsSvg()
    {
        var cut = await OpenSample();
        var documentId = (int) controller.Invocations["load"].Single().Arguments[0]!;

        await cut.InvokeAsync(() => cut.Instance.OnRenderQueue([0, 1, 72, 1, 0, 36]));

        // Polled, as RenderQueue_PushesEachRequestedImage explains.
        var deadline = DateTime.UtcNow.AddSeconds(30);
        while ((controller.Invocations["setPageSvg"].Count == 0 || controller.Invocations["setThumbnailSvg"].Count == 0) &&
               DateTime.UtcNow < deadline)
        {
            await Task.Delay(50);
        }

        var page = controller.Invocations["setPageSvg"].Single();
        await Assert.That(page.Arguments[0]).IsEqualTo(documentId);
        await Assert.That(page.Arguments[1]).IsEqualTo(1);
        await Assert.That((string) page.Arguments[2]!).Contains("<text ");
        await Assert.That(controller.Invocations["setThumbnailSvg"].Single().Arguments[1]).IsEqualTo(0);
        await Assert.That(controller.Invocations["setPageImage"].Count).IsEqualTo(0);

        // Before each, the browser's next task, asked of the script rather than of a timer.
        await Assert.That(controller.Invocations["pause"].Count).IsGreaterThanOrEqualTo(2);
    }

    // The script asks for pages as (kind, page, dpi) triples; each is rendered and pushed back. Painted
    // pages (VectorPages off).
    [Test]
    public async Task RenderQueue_PushesEachRequestedImage()
    {
        var cut = await OpenSample(_ => _.Add(_ => _.VectorPages, false));
        var documentId = (int) controller.Invocations["load"].Single().Arguments[0]!;

        await cut.InvokeAsync(() => cut.Instance.OnRenderQueue([0, 1, 72, 1, 0, 36]));

        // Polled rather than WaitForAssertion: bUnit re-checks that only when the component renders, and
        // the render worker pushes images to the script without re-rendering anything. A first render
        // builds the page's render context (its fonts), so allow it time.
        var deadline = DateTime.UtcNow.AddSeconds(30);
        while ((controller.Invocations["setPageImage"].Count == 0 || controller.Invocations["setThumbnail"].Count == 0) &&
               DateTime.UtcNow < deadline)
        {
            await Task.Delay(50);
        }

        var image = controller.Invocations["setPageImage"].Single();
        controller.VerifyInvoke("setThumbnail");
        await Assert.That(image.Arguments[0]).IsEqualTo(documentId);
        await Assert.That(image.Arguments[1]).IsEqualTo(1);
        await Assert.That(image.Arguments[3]).IsEqualTo(72);
    }

    [Test]
    public async Task Download_SavesTheOriginalFile()
    {
        var morph = JSInterop.SetupModule($"./{MorphAssets.Script}");
        morph.Mode = JSRuntimeMode.Loose;
        var cut = await OpenSample();

        await cut.Find("button[aria-label='Save a copy']").ClickAsync(new());

        var download = morph.Invocations["download"].Single();
        await Assert.That(download.Arguments[0]).IsEqualTo("minutes.docx");
        await Assert.That(download.Arguments[1]).IsEqualTo(ConversionService.Find(InputFormat.Docx).ContentType);
        await Assert.That(((byte[]) download.Arguments[2]!).AsSpan().SequenceEqual(Sample.DocxBytes)).IsTrue();
    }

    // A file Morph cannot read is the user's mistake, not a bug: no issue link.
    [Test]
    public async Task UnreadableFile_ShowsAnErrorWithoutAnIssueLink()
    {
        var cut = Render<MorphViewer>();

        await cut.InvokeAsync(() => cut.Instance.OpenAsync([1, 2, 3], "notes.txt", Sample.FontDirectory));

        await Assert.That(cut.Find(".error-message").TextContent).Contains("Can't read 'notes.txt'");
        await Assert.That(cut.FindAll(".error-report")).IsEmpty();
    }

    [Test]
    public async Task CorruptFile_ShowsAnErrorWithAnIssueLink()
    {
        var cut = Render<MorphViewer>();

        await cut.InvokeAsync(() => cut.Instance.OpenAsync([1, 2, 3], "broken.docx", Sample.FontDirectory));

        await Assert.That(cut.Find(".error-message").TextContent).StartsWith("Could not open the Word document");
        await Assert.That(cut.Find(".error-report a").GetAttribute("href")).StartsWith("https://github.com/Papyrine/Morph/issues/new?");
    }

    // The work of opening holds the one thread, and with it the screen: the progress bar is drawn first.
    // A file that cannot be opened tells whether the work has begun, by its error.
    [Test]
    public async Task Opening_ShowsTheProgressBar_BeforeTheWorkBegins()
    {
        var painted = controller.SetupVoid("painted", _ => true);
        var cut = Render<MorphViewer>();

        var opening = cut.InvokeAsync(() => cut.Instance.OpenAsync([1, 2, 3], "broken.docx", Sample.FontDirectory));
        await cut.WaitForStateAsync(() => controller.Invocations["painted"].Count == 1);

        await Assert.That(cut.Find(".progress-label").TextContent).Contains("Opening Word document…");
        await Assert.That(cut.FindAll(".viewer-empty")).IsEmpty();
        await Assert.That(cut.FindAll(".error-message")).IsEmpty();

        painted.SetVoidResult();
        await opening;

        await Assert.That(cut.Find(".error-message").TextContent).StartsWith("Could not open the Word document");
        await Assert.That(cut.FindAll(".viewer-overlay")).IsEmpty();
    }

    // A component renders before its parameters are acted on, here as it waits on the browser.
    [Test]
    public async Task AFileOnItsWay_ShowsTheProgressBar_FromTheFirstRender()
    {
        JSInterop.SetupModule($"./{MorphAssets.Script}").Setup<string?>("userAgent");

        var cut = Render<MorphViewer>(_ => _
            .Add(_ => _.Source, Sample.DocxBytes)
            .Add(_ => _.FileName, "minutes.docx"));

        await Assert.That(cut.FindAll(".viewer-overlay").Count).IsEqualTo(1);
        await Assert.That(cut.FindAll(".viewer-empty")).IsEmpty();
    }

    [Test]
    public async Task AUrlOnItsWay_ShowsTheProgressBar_FromTheFirstRender()
    {
        JSInterop.SetupModule($"./{MorphAssets.Script}").Setup<string?>("userAgent");

        var cut = Render<MorphViewer>(_ => _.Add(_ => _.Url, "files/minutes.docx"));

        await Assert.That(cut.FindAll(".viewer-overlay").Count).IsEqualTo(1);
        await Assert.That(cut.FindAll(".viewer-empty")).IsEmpty();
    }

    // The progress bar a download put up comes down again when what came is not a file that opens.
    [Test]
    public async Task AFileThatDoesNotOpen_LeavesNoProgressBar()
    {
        var cut = Render<MorphViewer>();
        await cut.InvokeAsync(() => cut.Instance.BeginBusy("Downloading notes.txt…"));

        await cut.InvokeAsync(() => cut.Instance.OpenAsync([1, 2, 3], "notes.txt", Sample.FontDirectory));

        await Assert.That(cut.FindAll(".viewer-overlay")).IsEmpty();
        await Assert.That(cut.Find(".error-message").TextContent).Contains("Can't read 'notes.txt'");
    }

    // Opening takes turns with the browser (Pacer). What can happen meanwhile: here the file has many pages
    // and every turn is over at once, and the first pause once a page is laid out lasts until it is let go. The
    // opening ran on to its end before what the test did meanwhile, on a busy machine, while no pause was held.
    static byte[] ManyPages { get; } = EditFixtures.Build(
        string.Concat(
            Enumerable.Range(0, 400)
                .Select(_ => EditFixtures.P("", EditFixtures.R($"Paragraph {_} of a file with a good many pages to lay out.")))));

    async Task<(IRenderedComponent<MorphViewer> Viewer, Task Opening, Action GoOn)> PartWayThroughOpening()
    {
        var cut = Render<MorphViewer>();
        var held = controller.SetupVoid("pause", _ => cut.FindAll(".progress-count").Count > 0);
        cut.Instance.turn = TimeSpan.Zero;
        var opening = cut.InvokeAsync(() => cut.Instance.OpenAsync(ManyPages, "many.docx", Sample.FontDirectory));
        // The count of pages laid out is shown from the first of them.
        await cut.WaitForElementAsync(".progress-count", TimeSpan.FromSeconds(30));
        return (cut, opening, () => held.SetVoidResult());
    }

    [Test]
    public async Task Opening_SaysHowFarItHasGot()
    {
        var (cut, opening, goOn) = await PartWayThroughOpening();

        await Assert.That(cut.Find(".progress-count").TextContent).StartsWith("Page ");
        await Assert.That(cut.Find(".progress-label").TextContent).Contains("Opening Word document…");
        await Assert.That(controller.Invocations["load"]).IsEmpty();

        // Nothing is held up by the rest of it.
        cut.Instance.turn = Timeout.InfiniteTimeSpan;
        await cut.InvokeAsync(() => cut.Instance.DisposeAsync().AsTask());
        goOn();
        await opening;
    }

    [Test]
    public async Task AFileOpenedMeanwhile_TakesOver()
    {
        var (cut, first, goOn) = await PartWayThroughOpening();

        cut.Instance.turn = Timeout.InfiniteTimeSpan;
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.DocxBytes, "minutes.docx", Sample.FontDirectory));
        // At its pause, not after the pages nobody will see.
        goOn();
        await first.WaitAsync(TimeSpan.FromSeconds(2));

        // Only the second file reached the pages, and the first's end is nobody's error.
        await Assert.That(controller.Invocations["load"].Count).IsEqualTo(1);
        await Assert.That(cut.Instance.fileName).IsEqualTo("minutes.docx");
        await Assert.That(cut.FindAll(".error-message")).IsEmpty();
        await Assert.That(cut.FindAll(".viewer-overlay")).IsEmpty();
    }

    [Test]
    public async Task ViewerDisposedMeanwhile_OpensNothing()
    {
        var (cut, opening, goOn) = await PartWayThroughOpening();

        await cut.InvokeAsync(() => cut.Instance.DisposeAsync().AsTask());
        goOn();
        await opening;

        await Assert.That(controller.Invocations["load"]).IsEmpty();
        await Assert.That(cut.Instance.HasDocument).IsFalse();
    }

    // The reader can cancel an opening, which ends at its next pause, not after the pages nobody will see:
    // nothing is open, nothing is reported, and another file can be opened.
    [Test]
    public async Task OpeningCancelled_OpensNothing()
    {
        var (cut, opening, goOn) = await PartWayThroughOpening();

        await cut.Find(".viewer-overlay-cancel").ClickAsync(new());
        goOn();
        await opening.WaitAsync(TimeSpan.FromSeconds(2));

        await Assert.That(controller.Invocations["load"]).IsEmpty();
        await Assert.That(cut.Instance.HasDocument).IsFalse();
        await Assert.That(cut.FindAll(".error-message")).IsEmpty();
        await Assert.That(cut.FindAll(".viewer-overlay")).IsEmpty();
        await Assert.That(cut.FindAll(".viewer-empty").Count).IsEqualTo(1);

        cut.Instance.turn = Timeout.InfiniteTimeSpan;
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.DocxBytes, "minutes.docx", Sample.FontDirectory));

        await Assert.That(controller.Invocations["load"].Count).IsEqualTo(1);
        await Assert.That(cut.Instance.fileName).IsEqualTo("minutes.docx");
    }

    // A cancel after the layout, while what is read off the pages is, ends the opening at its next pause
    // as well, not once the rest is read: the layout no longer checks it, and those steps do not.
    [Test]
    public async Task OpeningCancelledAfterItsLayout_EndsAtItsNextPause()
    {
        var pauses = 0;
        var cancelAt = int.MaxValue;
        IRenderedComponent<MorphViewer>? cut = null;
        Task? cancelling = null;
        controller.SetupVoid(
                "pause",
                _ =>
                {
                    if (++pauses == cancelAt)
                    {
                        cancelling = cut!.Find(".viewer-overlay-cancel").ClickAsync(new());
                    }

                    return true;
                })
            .SetVoidResult();

        // How many pauses the whole opening takes: the script asks for no pages here, so every pause is
        // the opening's. Its last are the pages' pictures being found (PicturesAsync), one a page.
        cut = Render<MorphViewer>();
        cut.Instance.turn = TimeSpan.Zero;
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(ManyPages, "many.docx", Sample.FontDirectory));
        var whole = pauses;
        await Assert.That(cut.Instance.pageCount).IsGreaterThan(3);

        pauses = 0;
        cancelAt = whole - 3;
        cut = Render<MorphViewer>();
        cut.Instance.turn = TimeSpan.Zero;
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(ManyPages, "many.docx", Sample.FontDirectory));
        await cancelling!;

        // The click is heard at the pause after the one it came in
        await Assert.That(pauses).IsLessThanOrEqualTo(cancelAt + 1);
        await Assert.That(controller.Invocations["load"].Count).IsEqualTo(1);
        await Assert.That(cut.Instance.HasDocument).IsFalse();
        await Assert.That(cut.FindAll(".error-message")).IsEmpty();
        await Assert.That(cut.FindAll(".viewer-overlay")).IsEmpty();
    }

    // A download is not the viewer's to cancel: its overlay has no Cancel.
    [Test]
    public async Task ADownload_OffersNoCancel()
    {
        var cut = Render<MorphViewer>();
        await cut.InvokeAsync(() => cut.Instance.BeginBusy("Downloading minutes.docx…"));

        await Assert.That(cut.FindAll(".viewer-overlay").Count).IsEqualTo(1);
        await Assert.That(cut.FindAll(".viewer-overlay-cancel")).IsEmpty();
    }

    [Test]
    public async Task OpeningInTurns_OpensTheSameDocument()
    {
        var atOnce = await OpenSample();
        var expected = controller.Invocations["load"][^1].Arguments;

        var cut = Render<MorphViewer>();
        cut.Instance.turn = TimeSpan.Zero;
        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.DocxBytes, "minutes.docx", Sample.FontDirectory));
        var found = controller.Invocations["load"][^1].Arguments;

        await Assert.That(((double[]) found[1]!).SequenceEqual((double[]) expected[1]!)).IsTrue();
        for (var page = 0; page < cut.Instance.pageCount; page++)
        {
            await Assert.That(cut.Instance.OnTextLayer((int) found[0]!, page)).IsEqualTo(atOnce.Instance.OnTextLayer((int) expected[0]!, page));
        }

        await Assert.That(cut.Instance.pageCount).IsEqualTo(atOnce.Instance.pageCount);
        await Assert.That(cut.FindAll(".progress-count")).IsEmpty();
    }

    // The pause between two turns is the browser's next task, asked of the script. A timer would wait 4ms
    // at the least before each turn.
    [Test]
    public async Task OpeningInTurns_PausesOnTheScript()
    {
        var cut = Render<MorphViewer>();
        cut.Instance.turn = TimeSpan.Zero;

        await cut.InvokeAsync(() => cut.Instance.OpenAsync(Sample.DocxBytes, "minutes.docx", Sample.FontDirectory));

        await Assert.That(controller.Invocations["pause"].Count).IsGreaterThan(1);
        await Assert.That(cut.Instance.HasDocument).IsTrue();
    }

    // Where the work has a thread of its own it is never left, and the script is not asked.
    [Test]
    public async Task OpeningAtOnce_NeverPauses()
    {
        await OpenSample();

        await Assert.That(controller.Invocations["pause"]).IsEmpty();
    }

    [Test]
    public async Task Dispose_ReleasesTheController()
    {
        var cut = await OpenSample();

        await cut.InvokeAsync(() => cut.Instance.DisposeAsync().AsTask());

        controller.VerifyInvoke("dispose");
    }
}
