/// <summary>
/// The Markdown export bounds how much a document can make it write, as the HTML export does: once
/// the output passes MaxOutputCharacters, what follows is left out a block, a list item or a table
/// row at a time, and so is an image that embedding would take past it, each with a warning.
/// </summary>
public class MarkdownExportLimitTests
{
    static ImageElement Image(int bytes) =>
        new()
        {
            ImageData = new byte[bytes],
            ContentType = "image/png",
            WidthPoints = 10,
            HeightPoints = 10
        };

    static (string Markdown, List<ExportWarning> Warnings) Export(ParsedDocument document, MarkdownExportOptions options)
    {
        List<ExportWarning> warnings = [];
        var markdown = MarkdownExporter.Export(document, options with
        {
            OnWarning = warnings.Add
        });
        return (markdown, warnings);
    }

    [Test]
    public async Task OutputPastTheLimit_StopsTheExport()
    {
        var paragraphs = Enumerable.Range(0, 200)
            .Select(_ => (DocumentElement) Para(TextRun($"Paragraph {_} with some words in it.")))
            .ToArray();

        var (markdown, warnings) = Export(Doc(paragraphs), new()
        {
            MaxOutputCharacters = 2000
        });

        await Assert.That(markdown).Contains("Paragraph 0 ");
        await Assert.That(markdown).DoesNotContain("Paragraph 199 ");
        await Assert.That(markdown.Length).IsLessThan(2100);
        await Assert.That(warnings.Single().Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    [Test]
    public async Task A_long_list_stops_between_its_items()
    {
        var items = Enumerable.Range(0, 400)
            .Select(_ => (DocumentElement) ListItem("•", 36, $"Item {_}"))
            .ToArray();

        var (markdown, warnings) = Export(Doc(items), new()
        {
            MaxOutputCharacters = 2000
        });

        await Assert.That(markdown).Contains("- Item 0\n");
        await Assert.That(markdown).DoesNotContain("Item 399");
        await Assert.That(markdown.Length).IsLessThan(2100);
        await Assert.That(warnings.Single().Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    [Test]
    public async Task A_long_table_stops_between_its_rows()
    {
        var table = Table([Row(true, "Name", "Value"), .. Enumerable.Range(0, 400).Select(_ => Row(false, $"Row {_}", $"{_ * 7}"))]);

        var (markdown, warnings) = Export(Doc(table), new()
        {
            MaxOutputCharacters = 2000
        });

        await Assert.That(markdown).StartsWith("| Name | Value |\n| --- | --- |\n| Row 0 | 0 |\n");
        await Assert.That(markdown).DoesNotContain("Row 399");
        await Assert.That(markdown).EndsWith(" |\n");
        await Assert.That(markdown.Length).IsLessThan(2100);
        await Assert.That(warnings.Single().Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    [Test]
    public async Task An_image_embedding_would_take_past_the_limit_is_left_out()
    {
        var (markdown, warnings) = Export(Doc(Image(300), Para(TextRun("Between.")), Image(3000), Para(TextRun("After."))), new()
        {
            MaxOutputCharacters = 2000
        });

        await Assert.That(markdown.Split("data:image/png;base64,").Length - 1).IsEqualTo(1);
        await Assert.That(markdown).Contains("Between.");
        await Assert.That(markdown).Contains("After.");
        await Assert.That(warnings.Single().Kind).IsEqualTo(WarningKind.LimitExceeded);
    }

    // A handler's image is a reference, not its bytes.
    [Test]
    public async Task An_image_handler_is_given_an_image_past_the_limit()
    {
        var (markdown, warnings) = Export(Doc(Image(3000)), new()
        {
            MaxOutputCharacters = 2000,
            ImageHandler = _ => "picture.png"
        });

        await Assert.That(markdown).Contains("](picture.png)");
        await Assert.That(warnings).IsEmpty();
    }

    [Test]
    public async Task WithNoLimit_EverythingIsWritten()
    {
        var paragraphs = Enumerable.Range(0, 200)
            .Select(_ => (DocumentElement) Para(TextRun($"Paragraph {_} with some words in it.")))
            .Append(Image(3000))
            .ToArray();

        var (markdown, warnings) = Export(Doc(paragraphs), new()
        {
            MaxOutputCharacters = null
        });

        await Assert.That(markdown).Contains("Paragraph 199 ");
        await Assert.That(markdown).Contains("data:image/png;base64,");
        await Assert.That(warnings).IsEmpty();
    }

    [Test]
    public async Task The_default_limit_is_the_html_export_s() =>
        await Assert.That(new MarkdownExportOptions().MaxOutputCharacters).IsEqualTo(new HtmlExportOptions().MaxOutputCharacters);
}
