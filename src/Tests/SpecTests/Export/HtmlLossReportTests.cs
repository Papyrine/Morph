/// <summary>
/// What the HTML export leaves out, or shows otherwise than Word does, is said through OnWarning
/// rather than dropped silently.
/// </summary>
public class HtmlLossReportTests
{
    static List<ExportWarning> Warnings(ParsedDocument document, HtmlExportOptions? options = null)
    {
        List<ExportWarning> warnings = [];
        HtmlExporter.Export(document, (options ?? new()) with
        {
            OnWarning = warnings.Add
        });
        return warnings;
    }

    static HeaderFooterContent Content(string text) =>
        new()
        {
            Elements = [Para(TextRun(text))]
        };

    [Test]
    public async Task APlainDocument_RaisesNothing() =>
        await Assert.That(Warnings(Doc(Para(TextRun("Text."))))).IsEmpty();

    [Test]
    public async Task HeaderVariants_LeftOut_AreReported()
    {
        var document = new ParsedDocument
        {
            PageSettings = new(),
            Elements = [Para(TextRun("Text."))],
            Header = Content("Default header"),
            EvenPageHeader = Content("Even header"),
            Footer = Content("Footer")
        };

        var warning = Warnings(document).Single();

        await Assert.That(warning.Kind).IsEqualTo(WarningKind.UnsupportedElement);
        await Assert.That(warning.Message).StartsWith("1 of the document's header and footer variants");
    }

    static ParsedDocument EquationAndTrackedChange() =>
        new()
        {
            PageSettings = new(),
            Elements = [Para(TextRun("Text."))],
            Features = new()
            {
                HasMath = true
            },
            TrackedChanges =
            [
                new()
                {
                    Id = "1",
                    Type = TrackedChangeType.Insertion,
                    Text = "added"
                }
            ]
        };

    [Test]
    public async Task EquationsAndTrackedChanges_AreReported()
    {
        var warnings = Warnings(
            EquationAndTrackedChange(),
            new()
            {
                WriteMathMl = false
            });

        await Assert.That(warnings.Count).IsEqualTo(2);
        await Assert.That(warnings.Any(_ => _.Message.StartsWith("Equations"))).IsTrue();
        await Assert.That(warnings.Any(_ => _.Message.StartsWith("1 tracked changes"))).IsTrue();
    }

    // MathML is written by default, so equations lose nothing worth a warning.
    [Test]
    public async Task Equations_AreNotReported_ByDefault()
    {
        var warnings = Warnings(EquationAndTrackedChange());

        await Assert.That(warnings.Count).IsEqualTo(1);
        await Assert.That(warnings[0].Message).StartsWith("1 tracked changes");
    }

    [Test]
    public async Task ImagesWithNowhereToGo_AreReportedOnce()
    {
        static ImageElement Image() =>
            new()
            {
                ImageData = [1, 2, 3],
                ContentType = "image/png",
                WidthPoints = 10,
                HeightPoints = 10
            };

        var warnings = Warnings(Doc(Image(), Image()), new()
        {
            EmbedImagesAsBase64 = false
        });

        await Assert.That(warnings.Single().Message).StartsWith("Images were left out");
    }

    [Test]
    public async Task LineNumbering_IsReported()
    {
        var document = new ParsedDocument
        {
            PageSettings = new()
            {
                LineNumbers = new()
            },
            Elements = [Para(TextRun("Text."))]
        };

        var warning = Warnings(document).Single();

        await Assert.That(warning.Message).StartsWith("Line numbering is not exported");
    }

    [Test]
    public async Task LineNumbering_InALaterSection_IsReported()
    {
        var document = Doc(
            Para(TextRun("First section.")),
            new SectionBreakElement
            {
                BreakType = SectionBreakType.Continuous,
                NewSectionSettings = new()
                {
                    LineNumbers = new()
                }
            },
            Para(TextRun("Second section.")));

        var warning = Warnings(document).Single();

        await Assert.That(warning.Message).StartsWith("Line numbering is not exported");
    }
}
