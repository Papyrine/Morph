/// <summary>
/// The HTML and Markdown exports take a cancellation and check it before each block they write, so a
/// long document stops part-way rather than running to the end.
/// </summary>
public class ExportCancellationTests
{
    static string DocxPath =>
        ProjectFiles.ProjectDirectory + "Inputs" + "word" + "bold_text" + "input.docx";

    static Cancel Cancelled()
    {
        using var source = new CancelSource();
        source.Cancel();
        return source.Token;
    }

    [Test]
    public async Task ConvertToHtml_Cancelled_Throws() =>
        await Assert.That(() => DocumentConverter.ConvertToHtml(DocxPath, cancel: Cancelled()))
            .Throws<OperationCanceledException>();

    [Test]
    public async Task ExportToMarkdown_Cancelled_Throws()
    {
        var document = new WordDocument(DocxPath);

        await Assert.That(() => document.ExportToMarkdown(cancel: Cancelled()))
            .Throws<OperationCanceledException>();
    }

    [Test]
    public async Task Html_CancelledPartWay_StopsBeforeTheNextBlock()
    {
        using var source = new CancelSource();
        var image = new ImageElement
        {
            ImageData = [1, 2, 3],
            ContentType = "image/png",
            WidthPoints = 10,
            HeightPoints = 10
        };
        var written = new List<string>();
        var document = Doc(Para(TextRun("Before.")), image, Para(TextRun("After.")));

        await Assert.That(
                () => HtmlExporter.Export(
                    document,
                    new()
                    {
                        ImageHandler = _ =>
                        {
                            written.Add("image");
                            source.Cancel();
                            return "image.png";
                        }
                    },
                    source.Token))
            .Throws<OperationCanceledException>();
        await Assert.That(written.Count).IsEqualTo(1);
    }

    [Test]
    public async Task Markdown_CancelledPartWay_StopsBeforeTheNextBlock()
    {
        using var source = new CancelSource();
        var image = new ImageElement
        {
            ImageData = [1, 2, 3],
            ContentType = "image/png",
            WidthPoints = 10,
            HeightPoints = 10
        };
        var document = Doc(Para(TextRun("Before.")), image, Para(TextRun("After.")));

        await Assert.That(
                () => MarkdownExporter.Export(
                    document,
                    new()
                    {
                        ImageHandler = _ =>
                        {
                            source.Cancel();
                            return "image.png";
                        }
                    },
                    source.Token))
            .Throws<OperationCanceledException>();
    }

    [Test]
    public async Task AnUncancelledExport_Completes() =>
        await Assert.That(DocumentConverter.ConvertToHtml(DocxPath, cancel: Cancel.None)).Contains("<strong>");
}
