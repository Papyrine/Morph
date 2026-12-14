/// <summary>
/// Footnotes and endnotes are two sequences, as in Word: the endnote reference shows Word's own mark
/// (i, ii by default) and links into a section of its own, and a note's body keeps its formatting
/// rather than being flattened to text.
/// </summary>
public class HtmlNoteExportTests
{
    static string Html(ParsedDocument document) =>
        HtmlExporter.Export(document, new()
        {
            EmitDocument = false
        });

    static ParsedDocument Cited() =>
        new()
        {
            PageSettings = new(),
            Elements =
            [
                Para(
                    TextRun("A"),
                    new Run
                    {
                        Text = "1",
                        FootnoteReferenceId = "2"
                    },
                    TextRun(" B"),
                    new Run
                    {
                        Text = "i",
                        EndnoteReferenceId = "5"
                    },
                    TextRun(" C"),
                    new Run
                    {
                        Text = "ii",
                        EndnoteReferenceId = "6"
                    })
            ],
            Footnotes =
            [
                new()
                {
                    Id = "2",
                    Text = "1 Bold and a link.",
                    Elements =
                    [
                        Para(
                            TextRun("1", vertical: VerticalRunAlignment.Superscript),
                            TextRun(" "),
                            TextRun("Bold", bold: true),
                            TextRun(" and a link."))
                    ]
                }
            ],
            Endnotes =
            [
                new()
                {
                    Id = "5",
                    Text = "First endnote."
                },
                new()
                {
                    Id = "6",
                    Text = "Second endnote."
                }
            ]
        };

    [Test]
    public async Task Endnotes_CountApartFromFootnotes_WithWordsMarks()
    {
        var html = Html(Cited());

        await Assert.That(html).Contains("""<sup class="footnote-ref"><a href="#fn-1" id="fnref-1">1</a></sup>""");
        await Assert.That(html).Contains("""<sup class="endnote-ref"><a href="#en-1" id="enref-1">i</a></sup>""");
        await Assert.That(html).Contains("""<sup class="endnote-ref"><a href="#en-2" id="enref-2">ii</a></sup>""");
        await Assert.That(html).Contains("""<section class="endnotes">""");
        await Assert.That(html).Contains("""<li id="en-2">""");
        await Assert.That(html).Contains("""<sup>ii</sup> Second endnote. <a href="#enref-2">↩</a>""");
    }

    [Test]
    public async Task ANotesBody_KeepsItsFormatting()
    {
        var html = Html(Cited());

        await Assert.That(html).Contains("<strong>Bold</strong>");
        await Assert.That(html).Contains("""<sup>1</sup>""");
        await Assert.That(html).Contains(""" and a link. <a href="#fnref-1">↩</a></p>""");
        // The note's own number is drawn by its body; the list draws none.
        await Assert.That(html).Contains("""<ol style="list-style: none; padding-left: 0">""");
    }
}
