using static EditDocuments;
using static ReviewDocuments;
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A picture inside a <c>w:hyperlink</c> (a logo, a social icon) is drawn as it is anywhere else: an inline
/// one stays in the line and carries the link as the link's text does, and a floating one floats.
/// </summary>
public class LinkedPictureTests
{
    const string section =
        "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr>";

    [Uri]
    const string address = "https://example.com/";

    // A real one-pixel PNG, so the parser reads it as a picture.
    static readonly byte[] pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    // "Before " and a 100pt by 50pt picture after it, wrapped as asked, then the picture's run put in a
    // link to the address.
    static IReadOnlyList<DocumentElement> Linked(PictureWrap wrap)
    {
        var docx = DocumentEditor.InsertPicture(Build(P(R("Before after")) + section), 0, 7, new(pixel, "image/png", 100, 50), Plain).Document;
        if (wrap != PictureWrap.Inline)
        {
            docx = DocumentEditor.SetPictureWrap(docx, 0, 7, wrap, Plain);
        }

        var stream = new MemoryStream();
        stream.Write(docx);
        stream.Position = 0;
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var main = document.MainDocumentPart!;
            var relationship = main.AddHyperlinkRelationship(new(address), true);
            var run = main.Document!.Body!.Descendants<W.Drawing>().Single().Ancestors<W.Run>().First();
            var link = new W.Hyperlink
            {
                Id = relationship.Id
            };
            run.InsertBeforeSelf(link);
            run.Remove();
            link.Append(run);
        }

        stream.Position = 0;
        return [.. new DocumentParser().Parse(stream).Elements];
    }

    [Test]
    public async Task AnInlinePicture_InALink_IsInTheLine_WithTheLink()
    {
        var runs = Linked(PictureWrap.Inline).Paragraph().Runs;

        var picture = runs.Single(_ => _.InlineImageData != null);
        await Assert.That(picture.HyperlinkUrl).IsEqualTo(address);
        await Assert.That(picture.InlineImageWidthPoints).IsEqualTo(100);
        await Assert.That(runs.Text()).IsEqualTo("Before after");
    }

    // Floating art is lifted out of the line, so the text either side of it is still one paragraph.
    [Test]
    public async Task AFloatingPicture_InALink_Floats()
    {
        var elements = Linked(PictureWrap.Square);

        await Assert.That(elements.OfType<FloatingImageElement>().Single().WidthPoints).IsEqualTo(100);
        await Assert.That(elements.OfType<ParagraphElement>().Single().Runs.Text()).IsEqualTo("Before after");
    }
}
