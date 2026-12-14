/// <summary>
/// A run can carry what its text does not: a built-up fraction (<see cref="Run.InlineFraction"/>)
/// or a chart (<see cref="Run.InlineChart"/>), each with empty <see cref="Run.Text"/>. Merging
/// runs of the same formatting keeps only the text, so neither may be merged; a paragraph holding
/// only one is not blank; and an inline chart is drawn.
/// </summary>
public class ExportInlineObjectTests
{
    static Run Fraction(string numerator, string denominator) =>
        new()
        {
            Text = "",
            Properties = new()
            {
                FontSizePoints = 11
            },
            InlineFraction = new([TextRun(numerator)], [TextRun(denominator)], 11, true)
        };

    static string Html(params DocumentElement[] elements) =>
        HtmlExporter.Export(Doc(elements), new()
        {
            EmitDocument = false
        });

    /// <summary>
    /// The fraction's run has the same formatting as the text before it, which merged the two and
    /// kept only the text: "x = " with no fraction after it.
    /// </summary>
    [Test]
    public async Task AFractionBesideTextOfTheSameFormatting_IsKept()
    {
        var html = Html(Para(TextRun("x = "), Fraction("1", "2"), TextRun(" of it")));

        await Assert.That(html).Contains("x = <span class=\"fraction\"");
        await Assert.That(html).Contains(">1</span>");
        await Assert.That(html).Contains(">2</span></span> of it");
    }

    [Test]
    public async Task AParagraphOfOnlyAFraction_IsNotASpacer()
    {
        var html = Html(Para(Fraction("3", "4")));

        await Assert.That(html).Contains("class=\"fraction\"");
        await Assert.That(html).DoesNotContain("&nbsp;");
    }

    [Test]
    public async Task Markdown_KeepsAFractionBesideText()
    {
        var markdown = MarkdownExporter.Export(Doc(Para(TextRun("x = "), Fraction("1", "2"))));

        await Assert.That(markdown.Trim()).IsEqualTo("x = 1/2");
    }

    /// <summary>
    /// chart_column_line holds a column chart and a line chart, each inline in its own paragraph.
    /// Only a pie had anything drawn (its slices, as the run's shape group); these two were left
    /// out of the export whole.
    /// </summary>
    [Test]
    public async Task AnInlineChart_IsDrawnInItsRunsBox()
    {
        var document = new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + "word" + "chart_column_line" + "input.docx");
        var html = HtmlExporter.Export(document, new()
        {
            EmitDocument = false
        });

        await Assert.That(html.Split("<svg style=\"width: 432pt;").Length - 1).IsEqualTo(2);
        await Assert.That(html).Contains(">Quarterly Sales</div></foreignObject>");
    }
}
