/// <summary>
/// A heading numbered by its style (the "1. Introduction" outline most reports and plans use) is a
/// heading, not a list item: grouped into a list it lost its level, its id (so its TOC entry went
/// nowhere) and its size. Each text export writes it as a heading, its number before its text.
/// </summary>
public class NumberedHeadingExportTests
{
    static ParagraphElement NumberedHeading(int level, string number, string text, ListMarkerSuffix suffix = ListMarkerSuffix.Tab)
    {
        var heading = Heading(level, text);
        return new()
        {
            Runs = heading.Runs,
            Properties = heading.Properties with
            {
                Numbering = new()
                {
                    Text = number,
                    Level = level - 1,
                    Suffix = suffix
                }
            }
        };
    }

    static ParsedDocument Outline() =>
        Doc(
            NumberedHeading(1, "1.", "Introduction"),
            Para(TextRun("Opening text.")),
            NumberedHeading(2, "1.1", "Scope"),
            ListItem("•", 18, "a bullet"),
            ListItem("•", 18, "another"),
            NumberedHeading(1, "2.", "Method"));

    [Test]
    public async Task Html_WritesANumberedHeadingAsAHeading()
    {
        var html = HtmlExporter.Export(Outline(), new()
        {
            EmitDocument = false
        });

        await Assert.That(html).Contains("""<span class="heading-number">1. </span>Introduction</h1>""");
        await Assert.That(html).Contains("""<span class="heading-number">1.1 </span>Scope</h2>""");
        await Assert.That(html).Contains("""<span class="heading-number">2. </span>Method</h1>""");
        await Assert.That(html).Contains("""<h1 id="introduction" """);

        // The bullets between them are still a list, and the only one.
        await Assert.That(html.Split("<ul").Length - 1).IsEqualTo(1);
        await Assert.That(html).DoesNotContain("<ol");
    }

    [Test]
    public async Task Html_ANumberedHeadingInACell_IsAHeading()
    {
        var html = HtmlExporter.Export(
            Doc(Table(new TableRow
            {
                Cells =
                [
                    new()
                    {
                        Content = [NumberedHeading(1, "3.", "Results")]
                    }
                ]
            })),
            new()
            {
                EmitDocument = false
            });

        await Assert.That(html).Contains("""<span class="heading-number">3. </span>Results</h1>""");
        await Assert.That(html).DoesNotContain("<ol");
    }

    [Test]
    public async Task Html_ANumberWithNoSuffix_TouchesTheText()
    {
        var html = HtmlExporter.Export(Doc(NumberedHeading(1, "A)", "Overview", ListMarkerSuffix.Nothing)), new()
        {
            EmitDocument = false
        });

        await Assert.That(html).Contains("""<span class="heading-number">A)</span>Overview</h1>""");
    }

    [Test]
    public async Task Html_TheNumber_TakesTheLevelsColour()
    {
        var heading = NumberedHeading(1, "4.", "Press Ctrl+V");
        var document = Doc(new ParagraphElement
        {
            Runs = heading.Runs,
            Properties = heading.Properties with
            {
                Numbering = heading.Properties.Numbering! with
                {
                    ColorHex = "E5B77A"
                }
            }
        });

        var html = HtmlExporter.Export(document, new()
        {
            EmitDocument = false
        });

        await Assert.That(html).Contains("""<span class="heading-number" style="color: #e5b77a">4. </span>""");
    }

    [Test]
    public async Task Markdown_WritesANumberedHeadingAsAHeading()
    {
        var markdown = MarkdownExporter.Export(Outline());

        await Assert.That(markdown).Contains("# 1. Introduction");
        await Assert.That(markdown).Contains("## 1.1 Scope");
        await Assert.That(markdown).Contains("# 2. Method");
    }

    [Test]
    public async Task Text_WritesANumberedHeadingAsALine()
    {
        var text = TextExporter.Export(Outline(), new());

        await Assert.That(text).Contains("1. Introduction\n");
        await Assert.That(text).Contains("1.1 Scope\n");
        await Assert.That(text).DoesNotContain("- Introduction");
    }
}
