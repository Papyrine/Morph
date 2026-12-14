/// <summary>
/// A section set in columns (<c>w:cols</c>) is written as one block in as many CSS columns, as far
/// apart, so a newsletter reads across its columns; the sections either side stay single.
/// </summary>
public class HtmlColumnExportTests
{
    [Test]
    public async Task AColumnSection_IsSetInColumns()
    {
        var document = new ParsedDocument
        {
            PageSettings = new(),
            Elements =
            [
                Para(TextRun("Masthead")),
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.Continuous,
                    NewSectionSettings = new()
                    {
                        ColumnCount = 3,
                        ColumnSpacing = 18
                    }
                },
                Para(TextRun("Story one")),
                Para(TextRun("Story two")),
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.Continuous,
                    NewSectionSettings = new()
                },
                Para(TextRun("Footer note"))
            ]
        };

        var html = HtmlExporter.Export(document, new()
        {
            EmitDocument = false
        });

        var open = html.IndexOf("""<div style="column-count: 3; column-gap: 18pt">""", StringComparison.Ordinal);
        await Assert.That(open).IsGreaterThan(html.IndexOf("Masthead", StringComparison.Ordinal));
        await Assert.That(html.IndexOf("Story one", StringComparison.Ordinal)).IsGreaterThan(open);
        var close = html.IndexOf("</div>", open, StringComparison.Ordinal);
        await Assert.That(close).IsGreaterThan(html.IndexOf("Story two", StringComparison.Ordinal));
        await Assert.That(close).IsLessThan(html.IndexOf("Footer note", StringComparison.Ordinal));
    }
}
