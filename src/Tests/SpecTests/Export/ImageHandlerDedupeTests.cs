/// <summary>
/// A picture repeated (the same byte array, at the same size and type) is handed to the image
/// handler once, and every occurrence takes the source it gave; another size is asked about again.
/// </summary>
public class ImageHandlerDedupeTests
{
    static readonly byte[] logo = [9, 8, 7, 6];

    static ImageElement Image(double width) =>
        new()
        {
            ImageData = logo,
            ContentType = "image/png",
            WidthPoints = width,
            HeightPoints = 50
        };

    static ParsedDocument Document() =>
        Doc(Image(100), Image(100), Image(100), Image(200));

    static string Handle(List<EmbeddedImage> received, EmbeddedImage image)
    {
        received.Add(image);
        return $"images/image-{image.Index}.png";
    }

    [Test]
    public async Task Html_AsksOncePerDistinctPicture()
    {
        List<EmbeddedImage> received = [];
        var html = HtmlExporter.Export(
            Document(),
            new()
            {
                ImageHandler = _ => Handle(received, _)
            });

        await Assert.That(received.Select(_ => (_.Index, _.WidthPoints))).IsEquivalentTo([(0, 100d), (1, 200d)]);
        await Assert.That(html.Split("src=\"images/image-0.png\"").Length).IsEqualTo(4);
        await Assert.That(html).Contains("src=\"images/image-1.png\"");
    }

    [Test]
    public async Task Markdown_AsksOncePerDistinctPicture()
    {
        List<EmbeddedImage> received = [];
        var markdown = MarkdownExporter.Export(
            Document(),
            new()
            {
                ImageHandler = _ => Handle(received, _)
            });

        await Assert.That(received.Count).IsEqualTo(2);
        await Assert.That(markdown.Split("(images/image-0.png)").Length).IsEqualTo(4);
        await Assert.That(markdown).Contains("(images/image-1.png)");
    }
}
