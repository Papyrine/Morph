using static ParseCancellationTests;

/// <summary>
/// A deck's parse checks its cancellation before it starts and before each slide, whose XML the SDK
/// loads as the slide is reached, so a long deck stops part way through being read rather than once
/// it has been. Each conversion that takes a cancellation hands it to the parse.
/// </summary>
public class PowerPointParseCancellationTests
{
    [Test]
    public async Task A_cancelled_parse_reads_nothing()
    {
        using var stream = new WatchedStream(Deck("One", "Two"));

        await Assert.That(() => new PowerPointDocument(stream, null, Cancelled()))
            .Throws<OperationCanceledException>();
        await Assert.That(stream.Reads).IsEqualTo(0);
    }

    [Test]
    [Arguments("powerpoint-document")]
    [Arguments("html")]
    [Arguments("html-stream")]
    [Arguments("markdown")]
    [Arguments("markdown-stream")]
    [Arguments("pdf")]
    [Arguments("images")]
    [Arguments("image-files")]
    public async Task A_conversion_cancelled_as_its_package_is_read_stops_in_the_parse(string conversion)
    {
        // Cancelled once the parse has started, by its first read of the package: a conversion whose
        // parse did not have the cancellation would read the whole deck and stop after it, in the
        // export or the layout.
        using var source = new CancelSource();
        using var stream = new WatchedStream(Deck("One", "Two"))
        {
            AfterRead = source.Cancel
        };

        var exception = await Assert.That(() => ConvertWith(conversion, stream, source.Token))
            .Throws<OperationCanceledException>();
        await Assert.That(exception!.StackTrace).Contains(nameof(PresentationParser));
    }

    static void ConvertWith(string conversion, Stream pptx, Cancel cancel)
    {
        switch (conversion)
        {
            case "powerpoint-document":
                _ = new PowerPointDocument(pptx, null, cancel);
                break;
            case "html":
                PowerPointConverter.ConvertToHtml(pptx, cancel: cancel);
                break;
            case "html-stream":
                PowerPointConverter.ConvertToHtml(pptx, Stream.Null, cancel: cancel);
                break;
            case "markdown":
                PowerPointConverter.ConvertToMarkdown(pptx, cancel: cancel);
                break;
            case "markdown-stream":
                PowerPointConverter.ConvertToMarkdown(pptx, Stream.Null, cancel: cancel);
                break;
            case "pdf":
                PdfPowerPointConverter.ConvertToPdf(pptx, null, cancel);
                break;
            case "images":
                new SkiaPowerPointConverter().ConvertToImageData(pptx, cancel: cancel);
                break;
            case "image-files":
                // Stopped in the parse, before any page is written or the directory made
                new SkiaPowerPointConverter().ConvertToImages(pptx, Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString()), cancel: cancel);
                break;
            default:
                throw new ArgumentException(conversion);
        }
    }

    // Parsed from a package held open for editing, whose parts are read from the stream as they are
    // opened: the first slide's XML is read as the parse reaches it, and that read cancels it. The
    // slide is parsed whole, and the check before the next slide stops the parse, the next slide's XML
    // never loaded.
    [Test]
    public async Task A_parse_cancelled_as_a_slide_is_read_stops_before_the_next_slide()
    {
        var noise = Noise(1);
        var package = DeckWithNoise(noise, "One", "Two");
        using var source = new CancelSource();
        using var stream = new WatchedStream(package);
        stream.CancelOnReading(Offset(package, noise), source);
        using var document = PresentationDocument.Open(
            stream,
            true,
            new()
            {
                AutoSave = false
            });
        var parser = new PresentationParser(DefaultFontSettings.DefaultFont, cancel: source.Token);

        await Assert.That(() => parser.ParsePresentation(document))
            .Throws<OperationCanceledException>();
        var slides = document.PresentationPart!.SlideParts
            .OrderBy(_ => _.Uri.OriginalString)
            .ToList();
        await Assert.That(slides[0].IsRootElementLoaded).IsTrue();
        await Assert.That(slides[1].IsRootElementLoaded).IsFalse();
    }

    [Test]
    public async Task An_uncancelled_parse_reads_the_whole_deck()
    {
        using var source = new CancelSource();
        using var stream = new MemoryStream(Deck("One", "Two"));

        var markdown = new PowerPointDocument(stream, null, source.Token).ExportToMarkdown();

        await Assert.That(markdown).Contains("Slide One");
        await Assert.That(markdown).Contains("Slide Two");
    }

    const string namespaces = """xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" """;

    // A deck of a slide for each of the given names, each slide a text box reading "Slide" and its
    // name, the slides' XML stored as it is
    static byte[] Deck(params string[] slides) =>
        Zip(Parts(slides, null));

    // The deck with noise in a comment in its first slide's XML
    static byte[] DeckWithNoise(string noise, params string[] slides) =>
        Zip(Parts(slides, noise));

    static IEnumerable<(string Name, byte[] Content, CompressionLevel Compression)> Parts(string[] slides, string? noise)
    {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var numbers = Enumerable.Range(1, slides.Length).ToList();
        yield return Xml(
            "[Content_Types].xml",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
             <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
             <Default Extension="xml" ContentType="application/xml"/>
             <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
             {string.Concat(numbers.Select(_ => $"<Override PartName=\"/ppt/slides/slide{_}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>"))}
             </Types>
             """);
        yield return Xml(
            "_rels/.rels",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
             <Relationship Id="rIdPresentation" Type="{relationships}/officeDocument" Target="ppt/presentation.xml"/>
             </Relationships>
             """);
        yield return Xml(
            "ppt/presentation.xml",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <p:presentation {namespaces}>
             <p:sldIdLst>{string.Concat(numbers.Select(_ => $"<p:sldId id=\"{255 + _}\" r:id=\"rIdSlide{_}\"/>"))}</p:sldIdLst>
             <p:sldSz cx="9144000" cy="6858000"/>
             </p:presentation>
             """);
        yield return Xml(
            "ppt/_rels/presentation.xml.rels",
            $"""
             <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
             <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
             {string.Concat(numbers.Select(_ => $"<Relationship Id=\"rIdSlide{_}\" Type=\"{relationships}/slide\" Target=\"slides/slide{_}.xml\"/>"))}
             </Relationships>
             """);
        foreach (var number in numbers)
        {
            var comment = number == 1 && noise != null ? $"<!--{noise}-->" : "";
            yield return StoredXml(
                $"ppt/slides/slide{number}.xml",
                $"""
                 <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                 <p:sld {namespaces}>{comment}<p:cSld><p:spTree>
                 <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
                 <p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                 <p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                 <p:txBody><a:bodyPr/><a:p><a:r><a:t>Slide {slides[number - 1]}</a:t></a:r></a:p></p:txBody></p:sp>
                 </p:spTree></p:cSld></p:sld>
                 """);
        }
    }
}
