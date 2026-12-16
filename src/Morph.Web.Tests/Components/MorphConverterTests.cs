// The converter widget the Morph.Blazor package ships. It owns the whole upload → preview → convert →
// download flow, so these are the tests of what the app actually shows.

public class MorphConverterTests : BunitTestContext
{
    public MorphConverterTests() =>
        JSInterop.Mode = JSRuntimeMode.Loose;

    [Test]
    public Task LayoutStructure()
    {
        var cut = Render<MorphConverter>();

        return Verify(cut);
    }

    [Test]
    public async Task InitialRender_ShowsUploadPrompt()
    {
        var cut = Render<MorphConverter>();

        await Assert.That(cut.Find(".file-drop-text strong").TextContent).IsEqualTo("Choose an Office file");
        await Assert.That(cut.FindAll(".convert-panel")).IsEmpty();
    }

    // The upload box names the formats offered, so one that cannot be chosen is never promised.
    [Test]
    [Arguments(new[]
    {
        OutputFormat.Png,
        OutputFormat.Html,
        OutputFormat.Markdown,
        OutputFormat.Text
    }, "PNG, HTML, Markdown or plain text")]
    [Arguments(new[]
    {
        OutputFormat.Html,
        OutputFormat.Pdf
    }, "HTML or PDF")]
    [Arguments(new[]
    {
        OutputFormat.Pdf
    }, "PDF")]
    public async Task InitialRender_NamesTheFormatsOffered(OutputFormat[] formats, string expected)
    {
        var cut = Render<MorphConverter>(_ => _.Add(_ => _.Formats, formats.Select(_ => ConversionService.Find(_)!).ToList()));

        await Assert.That(cut.Find(".file-drop-text strong + span").TextContent)
            .IsEqualTo($"Word .docx, Excel .xlsx or PowerPoint .pptx — converted to {expected}");
    }

    // One sample button per readable format, each labelled with that format's short name.
    [Test]
    public async Task InitialRender_ShowsASampleButtonPerReadableFormat()
    {
        var cut = Render<MorphConverter>();

        var labels = cut.FindAll(".sample-btn").Select(_ => _.TextContent.Trim()).ToList();

        await Assert.That(labels.Count).IsEqualTo(ConversionService.ReadableFormats.Count);
        foreach (var format in ConversionService.ReadableFormats)
        {
            await Assert.That(labels).Contains($"Sample {format.ShortName}");
        }
    }

    // Samples are opt-out for a host that only wants its users uploading their own files.
    [Test]
    public async Task ShowSamplesFalse_DropsTheSampleRow()
    {
        var cut = Render<MorphConverter>(_ => _.Add(_ => _.ShowSamples, false));

        await Assert.That(cut.FindAll(".sample-btn")).IsEmpty();
        await Assert.That(cut.FindAll(".upload-or")).IsEmpty();
        // The upload panel itself is untouched.
        await Assert.That(cut.FindAll(".file-drop").Count).IsEqualTo(1);
    }

    // Extra classes and arbitrary attributes land on the root element, so a host can position the widget
    // in its own layout without wrapping it.
    [Test]
    public async Task Class_AndSplattedAttributes_ReachTheRootElement()
    {
        var cut = Render<MorphConverter>(_ => _
            .Add(_ => _.Class, "wide")
            .AddUnmatched("data-test", "converter"));

        var root = cut.Find("div.converter");
        await Assert.That(root.GetAttribute("class")).IsEqualTo("converter wide");
        await Assert.That(root.GetAttribute("data-test")).IsEqualTo("converter");
    }

    static byte[] ManyPages { get; } = EditFixtures.Build(
        string.Concat(
            Enumerable.Range(0, 400)
                .Select(_ => EditFixtures.P("", EditFixtures.R($"Paragraph {_} of a file with a good many pages to paint.")))));

    // A file uploaded and its preview painted, with the fonts the tests have: FontStore's are the browser's.
    async Task<(IRenderedComponent<MorphConverter> Converter, BunitJSModuleInterop Script)> Loaded(OutputFormat target)
    {
        var script = JSInterop.SetupModule($"./{MorphAssets.Script}");
        script.Mode = JSRuntimeMode.Loose;
        var cut = Render<MorphConverter>(_ => _.Add(_ => _.InitialTarget, target));
        cut.Instance.fonts = () => Task.FromResult(Sample.FontDirectory);
        cut.FindComponent<Microsoft.AspNetCore.Components.Forms.InputFile>().UploadFiles(InputFileContent.CreateFromBinary(ManyPages, "many.docx"));
        await cut.WaitForStateAsync(() => cut.FindAll(".convert-btn:not([disabled])").Count == 1, TimeSpan.FromSeconds(60));
        return (cut, script);
    }

    // How many Cancel buttons the converter shows as the save hands its file to the browser
    static List<int> CancelsAtDownload(IRenderedComponent<MorphConverter> cut, BunitJSModuleInterop script)
    {
        var cancels = new List<int>();
        script.SetupVoid(
                "download",
                _ =>
                {
                    cancels.Add(cut.FindAll(".convert-cancel-btn").Count);
                    return true;
                })
            .SetVoidResult();
        return cancels;
    }

    // A PNG save paints a page at a time, so the reader can cancel it between two: nothing is saved,
    // nothing is reported, and Save is offered again.
    [Test]
    public async Task APngSave_OffersCancel_WhichEndsItWithNothingSaved()
    {
        var (cut, script) = await Loaded(OutputFormat.Png);
        var cancels = CancelsAtDownload(cut, script);

        var saving = cut.Find(".convert-btn").ClickAsync(new());
        await cut.WaitForElementAsync(".convert-cancel-btn", TimeSpan.FromSeconds(30));
        await cut.Find(".convert-cancel-btn").ClickAsync(new());
        await saving;

        await Assert.That(script.Invocations["download"]).IsEmpty();
        await Assert.That(cut.FindAll(".convert-cancel-btn")).IsEmpty();
        await Assert.That(cut.FindAll(".error")).IsEmpty();
        await Assert.That(cut.FindAll(".convert-btn:not([disabled])").Count).IsEqualTo(1);

        // And the next save, left alone, saves, its Cancel shown until it does
        await cut.Find(".convert-btn").ClickAsync(new());

        await Assert.That(script.Invocations["download"].Single().Arguments[0]).IsEqualTo("many.zip");
        await Assert.That(cancels).IsEquivalentTo([1]);
        await Assert.That(cut.FindAll(".convert-cancel-btn")).IsEmpty();
    }

    // The other formats are written in one piece, which a click could not come between: no Cancel.
    [Test]
    public async Task AMarkdownSave_OffersNoCancel()
    {
        var (cut, script) = await Loaded(OutputFormat.Markdown);
        var cancels = CancelsAtDownload(cut, script);

        await cut.Find(".convert-btn").ClickAsync(new());

        await Assert.That(script.Invocations["download"].Single().Arguments[0]).IsEqualTo("many.md");
        await Assert.That(cancels).IsEquivalentTo([0]);
    }
}
