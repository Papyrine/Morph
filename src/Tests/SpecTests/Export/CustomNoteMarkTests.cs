// Morph has its own Run, Paragraph and Footnote in scope here, so the OOXML ones are qualified.
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A note cited with a mark of the author's own (<c>w:customMarkFollows</c>) shows that mark, the
/// text after its reference, instead of a number, and takes no number from the sequence: the next
/// numbered note is still 1.
/// </summary>
public class CustomNoteMarkTests
{
    static MemoryStream Package()
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = package.AddMainDocumentPart();
            mainPart.Document = new(
                new W.Body(
                    new W.Paragraph(
                        new W.Run(new W.Text("Starred")),
                        new W.Run(new W.FootnoteReference
                        {
                            Id = 1,
                            CustomMarkFollows = true
                        }),
                        new W.Run(new W.Text("*")),
                        new W.Run(new W.Text(" and numbered")),
                        new W.Run(new W.FootnoteReference
                        {
                            Id = 2
                        }))));
            var footnotesPart = mainPart.AddNewPart<FootnotesPart>();
            footnotesPart.Footnotes = new(
                new W.Footnote(new W.Paragraph(new W.Run(new W.Text("* The starred note."))))
                {
                    Id = 1
                },
                new W.Footnote(
                    new W.Paragraph(
                        new W.Run(new W.FootnoteReferenceMark()),
                        new W.Run(new W.Text(" The numbered note."))))
                {
                    Id = 2
                });
        }

        stream.Position = 0;
        return stream;
    }

    [Test]
    public async Task TheParser_GivesACustomMarkNoNumber()
    {
        var document = new DocumentParser().Parse(Package());
        var runs = ((ParagraphElement) document.Elements[0]).Runs;

        await Assert.That(runs.Single(_ => _.FootnoteReferenceId == "1").Text).IsEqualTo("");
        await Assert.That(runs.Single(_ => _.FootnoteReferenceId == "2").Text).IsEqualTo("1");
        await Assert.That(document.Footnotes.Single(_ => _.Id == "1").CustomMark).IsTrue();
        await Assert.That(document.Footnotes.Single(_ => _.Id == "2").CustomMark).IsFalse();
    }

    [Test]
    public async Task Html_ShowsTheAuthorsMark()
    {
        var html = DocumentConverter.ConvertToHtml(Package(), new HtmlExportOptions
        {
            EmitDocument = false
        });

        await Assert.That(html).Contains("""<a class="footnote-ref" href="#fn-1" id="fnref-1" aria-label="Note"></a><span style="font-kerning: normal; font-size: 12pt;">*""");
        await Assert.That(html).Contains("""<sup class="footnote-ref"><a href="#fn-2" id="fnref-2">1</a></sup>""");
    }
}
