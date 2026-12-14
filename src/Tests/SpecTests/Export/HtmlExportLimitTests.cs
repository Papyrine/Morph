/// <summary>
/// The HTML export bounds what a document can make it write: an image past a size, tables nested past
/// a depth, and output past a length are left out, each with a warning saying which limit it reached.
/// </summary>
public class HtmlExportLimitTests
{
    static ImageElement Image(int bytes) =>
        new()
        {
            ImageData = new byte[bytes],
            ContentType = "image/png",
            WidthPoints = 10,
            HeightPoints = 10
        };

    static (string Html, List<ExportWarning> Warnings) Export(ParsedDocument document, HtmlExportOptions options)
    {
        List<ExportWarning> warnings = [];
        var html = HtmlExporter.Export(document, options with
        {
            EmitDocument = false,
            OnWarning = warnings.Add
        });
        return (html, warnings);
    }

    [Test]
    public async Task AnImagePastTheLimit_IsLeftOut()
    {
        var (html, warnings) = Export(Doc(Image(2000), Image(10)), new()
        {
            MaxImageBytes = 1000
        });

        await Assert.That(html.Split("<img").Length - 1).IsEqualTo(1);
        await Assert.That(warnings.Count).IsEqualTo(1);
        await Assert.That(warnings[0].Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    [Test]
    public async Task TablesNestedPastTheLimit_AreLeftOut()
    {
        var table = Table(new TableRow
        {
            Cells = [Cell("innermost")]
        });
        for (var level = 0; level < 4; level++)
        {
            table = Table(new TableRow
            {
                Cells =
                [
                    new()
                    {
                        Content = [Para(TextRun($"level {level}")), table]
                    }
                ]
            });
        }

        var (html, warnings) = Export(Doc(table), new()
        {
            MaxTableNesting = 3
        });

        await Assert.That(html.Split("<table").Length - 1).IsEqualTo(3);
        await Assert.That(html).DoesNotContain("innermost");
        await Assert.That(warnings.Single().Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    [Test]
    public async Task OutputPastTheLimit_StopsTheExport()
    {
        var paragraphs = Enumerable.Range(0, 200)
            .Select(_ => (DocumentElement) Para(TextRun($"Paragraph {_} with some words in it.")))
            .ToArray();

        var (html, warnings) = Export(Doc(paragraphs), new()
        {
            MaxOutputCharacters = 2000
        });

        await Assert.That(html).Contains("Paragraph 0 ");
        await Assert.That(html).DoesNotContain("Paragraph 199 ");
        await Assert.That(warnings.Single().Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    [Test]
    public async Task WithNoLimits_EverythingIsWritten()
    {
        var (html, warnings) = Export(Doc(Image(2000), Para(TextRun("text"))), new()
        {
            MaxImageBytes = null,
            MaxTableNesting = null,
            MaxOutputCharacters = null
        });

        await Assert.That(html).Contains("<img");
        await Assert.That(html).Contains("text");
        await Assert.That(warnings).IsEmpty();
    }
}
