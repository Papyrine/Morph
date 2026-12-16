/// <summary>
/// A parse of a package no one else holds (<c>DocumentParser.ParseOwned</c>, which <c>Parse(Stream)</c>
/// is) takes each of the body's elements out of it once a later block has been read, so that the SDK's
/// tree of the body and the parsed document are never both held whole. What is read off the body beside
/// its blocks (<c>BodyScan</c>) is worked out as the scan walks it, the paragraph each comment and
/// bookmark stands in and the field codes, rather than from lists of the body's paragraphs and runs,
/// which would keep them.
/// </summary>
public class BodyReleaseTests
{
    const string namespaces = """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" """;

    const string blocks = """
                          <w:p><w:r><w:t>zero</w:t></w:r></w:p>
                          <w:p><w:r><w:t>one</w:t></w:r></w:p>
                          <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                          <w:p><w:r><w:t>two</w:t></w:r></w:p>
                          <w:p><w:r><w:t>last</w:t></w:r></w:p>
                          <w:sectPr/>
                          """;

    [Test]
    public async Task An_owned_parse_takes_the_body_apart_as_it_reads_it()
    {
        using var package = Open(blocks);
        var document = new DocumentParser().ParseOwned(package);
        var body = package.MainDocumentPart!.Document!.Body!;

        // The last block stays, as the next paragraph would look back at it, and so does what follows it.
        await Assert.That(body.ChildElements.Count).IsEqualTo(2);
        await Assert.That(body.FirstChild!.InnerText).IsEqualTo("last");
        await Assert.That(document.Elements.Count).IsEqualTo(5);
        await Assert.That(document.Elements.Paragraphs().Select(_ => _.Runs[0].Text)).IsEquivalentTo(["zero", "one", "two", "last"]);
    }

    [Test]
    public async Task A_paragraph_still_sees_the_block_before_what_stands_between()
    {
        // Two items of one list with auto spacing have none between them (AutoSpacingTests), which the
        // second learns by looking back past the bookmark at the first: an element that is not a block
        // lets nothing go.
        const string numbering = """<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>""";
        const string item = """<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/></w:pPr>""";
        using var package = Open(
            $"""
             <w:p>{item}<w:r><w:t>one</w:t></w:r></w:p>
             <w:bookmarkStart w:id="0" w:name="between"/><w:bookmarkEnd w:id="0"/>
             <w:p>{item}<w:r><w:t>two</w:t></w:r></w:p>
             """,
            numbering: numbering);
        var document = new DocumentParser().ParseOwned(package);
        var paragraphs = document.Elements.Paragraphs().ToList();

        await Assert.That(paragraphs[0].Properties.SpacingBeforePoints).IsEqualTo(14);
        await Assert.That(paragraphs[1].Properties.SpacingBeforePoints).IsEqualTo(0);
    }

    [Test]
    public async Task A_borrowed_parse_leaves_the_body_whole()
    {
        using var package = Open(blocks);
        new DocumentParser().Parse(package);

        await Assert.That(package.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(6);
    }

    [Test]
    public async Task A_parse_capturing_sources_leaves_the_body_whole()
    {
        // Its sources are counted across the whole tree before the body is read, which keeps it.
        using var package = Open(blocks);
        new DocumentParser(captureSources: true).ParseOwned(package);

        await Assert.That(package.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(6);
    }

    [Test]
    public async Task Comments_and_bookmarks_take_the_paragraph_they_stand_in()
    {
        // The paragraphs in document order: zero 0, one 1, cell 2, outer 3, and inner 4, which stands in
        // outer's text box. A bookmark after the box is outer's, though the scan met inner last.
        const string body = """
                            <w:p><w:r><w:t>zero</w:t></w:r></w:p>
                            <w:bookmarkStart w:id="0" w:name="between"/><w:bookmarkEnd w:id="0"/>
                            <w:p><w:bookmarkStart w:id="1" w:name="in_one"/><w:r><w:t>one</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
                            <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:commentRangeStart w:id="7"/><w:r><w:t>cell</w:t></w:r><w:commentRangeEnd w:id="7"/></w:p></w:tc></w:tr></w:tbl>
                            <w:p><w:r><w:pict><v:shape style="width:100pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:bookmarkStart w:id="2" w:name="in_inner"/><w:r><w:t>inner</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r><w:bookmarkStart w:id="3" w:name="after_box"/><w:r><w:t>outer</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>
                            <w:p><w:r><w:t>last</w:t></w:r></w:p>
                            """;
        using var package = Open(body, comments: """<w:comment w:id="7" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>""");
        var document = new DocumentParser().ParseOwned(package);
        var bookmarks = document.Bookmarks.ToDictionary(_ => _.Name);

        await Assert.That(bookmarks["between"].ParagraphIndex).IsNull();
        await Assert.That(bookmarks["in_one"].ParagraphIndex).IsEqualTo(1);
        await Assert.That(bookmarks["in_one"].Paragraph!.Runs[0].Text).IsEqualTo("one");
        await Assert.That(bookmarks["in_inner"].ParagraphIndex).IsEqualTo(4);
        await Assert.That(bookmarks["after_box"].ParagraphIndex).IsEqualTo(3);
        await Assert.That(document.Comments.Single().AnchorParagraphIndex).IsEqualTo(2);
    }

    [Test]
    public async Task Field_codes_are_read_as_the_body_is_walked()
    {
        // The complex fields in document order, each across runs of its own, then the simple ones.
        const string body = """
                            <w:p><w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Ann</w:t></w:r></w:fldSimple></w:p>
                            <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TITLE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Report</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
                            <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SUBJECT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Sales</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
                            """;
        using var package = Open(body);
        var document = new DocumentParser().ParseOwned(package);

        await Assert.That(string.Join(" | ", document.FieldCodes.Select(_ => $"{_.Instruction}={_.Result}"))).IsEqualTo("TITLE=Report | SUBJECT=Sales | AUTHOR=Ann");
    }

    static WordprocessingDocument Open(string body, string? comments = null, string? numbering = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {namespaces}><w:body>{body}</w:body></w:document>")];
            if (comments != null)
            {
                main.AddNewPart<WordprocessingCommentsPart>().Comments = [with($"<w:comments {namespaces}>{comments}</w:comments>")];
            }

            if (numbering != null)
            {
                main.AddNewPart<NumberingDefinitionsPart>().Numbering = [with($"<w:numbering {namespaces}>{numbering}</w:numbering>")];
            }
        }

        stream.Position = 0;
        return WordprocessingDocument.Open(stream, false);
    }
}
