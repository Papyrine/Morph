/// <summary>
/// The document's core properties ride in the HTML head as <c>&lt;meta&gt;</c> tags, under the names
/// OfficeIMO gives them, unless <see cref="HtmlExportOptions.WriteDocumentProperties"/> is off; its
/// custom properties only when <see cref="HtmlExportOptions.WriteCustomProperties"/> is on.
/// </summary>
public class HtmlDocumentPropertiesTests
{
    static readonly ParsedDocument document = new()
    {
        PageSettings = new(),
        Elements = [Para(TextRun("Text."))],
        Metadata = new()
        {
            Title = "Plan",
            Author = "Ann <Lee>",
            Description = "The plan for 2027",
            Keywords = "plan; budget",
            Subject = "Planning",
            CustomProperties =
            [
                new("Client", "Contoso & Co"),
                new("Empty", " ")
            ]
        }
    };

    [Test]
    public async Task TheCoreProperties_AreMetaTags()
    {
        var html = HtmlExporter.Export(document);

        await Assert.That(html).Contains("""<meta name="author" content="Ann &lt;Lee&gt;">""");
        await Assert.That(html).Contains("""<meta name="description" content="The plan for 2027">""");
        await Assert.That(html).Contains("""<meta name="keywords" content="plan; budget">""");
        await Assert.That(html).Contains("""<meta name="subject" content="Planning">""");
    }

    [Test]
    public async Task CustomProperties_AreLeftOutByDefault() =>
        await Assert.That(HtmlExporter.Export(document)).DoesNotContain("word:custom:");

    [Test]
    public async Task CustomProperties_AreWrittenWhenAskedFor()
    {
        var html = HtmlExporter.Export(document, new() {WriteCustomProperties = true});

        await Assert.That(html).Contains("""<meta name="word:custom:Client" content="Contoso &amp; Co">""");
        await Assert.That(html).DoesNotContain("word:custom:Empty");
    }

    [Test]
    public async Task TurnedOff_TheCorePropertiesAreLeftOut()
    {
        var html = HtmlExporter.Export(document, new() {WriteDocumentProperties = false});

        await Assert.That(html).DoesNotContain("<meta name=\"author\"");
        await Assert.That(html).Contains("<title>Plan</title>");
    }

    [Test]
    public async Task AFragment_HasNone() =>
        await Assert.That(HtmlExporter.Export(document, new() {EmitDocument = false, WriteCustomProperties = true})).DoesNotContain("<meta");
}
