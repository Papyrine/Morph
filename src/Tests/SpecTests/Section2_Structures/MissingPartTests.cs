using static EditDocuments;

// A relationship to a part the package does not hold. The SDK throws for each; Word opens the file with a
// placeholder for a missing picture, and without most other parts, and calls it corrupt only for those it
// needs (probed over COM, Word 16, 2026-12-24).
public class MissingPartTests
{
    const string officeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    static byte[] Document(string kind, string target) =>
        RawDocx.Build(
            """
            <w:p><w:r><w:t>Before</w:t></w:r></w:p>
            <w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rMissing"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
            <w:p><w:r><w:t>After</w:t></w:r></w:p>
            """,
            documentRelationships: $"""<Relationship Id="rMissing" Type="{officeRelationships}/{kind}" Target="{target}"/>""");

    [Test]
    [Arguments("image", "media/missing.png")]
    [Arguments("image", "../NULL")]
    [Arguments("image", "NULL")]
    [Arguments("oleObject", "embeddings/missing.bin")]
    [Arguments("styles", "styles.xml")]
    [Arguments("numbering", "numbering.xml")]
    [Arguments("fontTable", "fontTable.xml")]
    public async Task The_file_opens_without_it(string kind, string target)
    {
        var docx = Document(kind, target);
        await Assert.That(Text(RawDocx.Parse(docx))).IsEqualTo("Before|After");
        await Assert.That(Outline(docx)).IsEqualTo("Before|After");
        await Assert.That(DocumentReview.Read(docx).Changes).IsEmpty();
    }

    [Test]
    [Arguments("theme", "theme/theme1.xml")]
    [Arguments("header", "header1.xml")]
    public async Task A_part_word_needs_is_still_missed(string kind, string target) =>
        await Assert.That(() => RawDocx.Parse(Document(kind, target))).Throws<InvalidOperationException>();

    // The edit keeps the relationship, led to NULL: with none by that name the picture's markup would name
    // a relationship the part does not have
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task The_file_is_edited(bool captured)
    {
        var docx = Document("image", "../NULL");
        byte[] first;
        byte[] second;
        using (captured ? DocumentReading.Capture() : null)
        {
            if (captured)
            {
                DocumentReading.Prepare(docx);
            }

            first = DocumentEditor.Rewrite(docx, 0, [Reads(T(0, "Earlier"))], Plain).Document;
            second = DocumentEditor.Rewrite(first, 2, [Reads(T(0, "Later"))], Plain).Document;
        }

        await Assert.That(Text(RawDocx.Parse(first))).IsEqualTo("Earlier|After");
        await Assert.That(Text(RawDocx.Parse(second))).IsEqualTo("Earlier|Later");

        using var package = WordprocessingDocument.Open(new MemoryStream(second), false);
        var picture = package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single();
        await Assert.That(picture.Embed?.Value).IsEqualTo("rMissing");

        using var zip = new ZipArchive(new MemoryStream(second));
        using var reader = new StreamReader(zip.GetEntry("word/_rels/document.xml.rels")!.Open());
        await Assert.That(await reader.ReadToEndAsync()).Contains("Target=\"NULL\"");
    }

    static string Text(ParsedDocument document) =>
        string.Join('|', document.Elements.OfType<ParagraphElement>().Select(_ => string.Concat(_.Runs.Select(run => run.Text))).Where(_ => _.Length > 0));

    static string Outline(byte[] docx) =>
        string.Join('|', DocumentOutline.Read(docx).Paragraphs.Select(_ => string.Concat(_.Units.Where(unit => unit.Kind == EditUnitKind.Text).Select(unit => unit.Text))).Where(_ => _.Length > 0));
}
