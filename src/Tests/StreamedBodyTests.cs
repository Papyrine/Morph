using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// A parse of a package no one else holds (<c>DocumentParser.ParseOwned</c>, which <c>Parse(Stream)</c>
/// is) never loads the SDK's tree of the whole body. A first pass over the main part's XML reads what the
/// parse needs of the whole body before it starts (<c>BodyOutline</c>), then the body is read a stretch at
/// a time (<c>BodyReader</c>), each stretch loaded as the SDK loads a part (<c>PartLoader</c>), and each of
/// its elements is let go once a later block has been parsed. What is read off the body beside its blocks
/// (<c>BodyScan</c>) is worked out as each element is walked. Most tests here read one node of the XML at
/// a time, so that each block, and each look from one to another, falls in a stretch of its own.
/// </summary>
public class StreamedBodyTests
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

    static DocumentParser Streamed() =>
        new()
        {
            BodyStretchBytes = 1
        };

    [Test]
    public async Task An_owned_parse_never_loads_the_main_part_tree()
    {
        using var package = Open(blocks);
        var document = Streamed().ParseOwned(package);

        await Assert.That(package.MainDocumentPart!.IsRootElementLoaded).IsFalse();
        await Assert.That(document.Elements.Count).IsEqualTo(5);
        await Assert.That(document.Elements.Paragraphs().Select(_ => _.Runs[0].Text)).IsEquivalentTo(["zero", "one", "two", "last"]);
    }

    [Test]
    public async Task A_borrowed_parse_reads_the_body_from_its_tree()
    {
        using var package = Open(blocks);
        new DocumentParser().Parse(package);

        await Assert.That(package.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(6);
    }

    [Test]
    public async Task A_parse_capturing_sources_reads_the_body_from_its_tree()
    {
        // Its sources are counted across the whole tree before the body is read, each by the tree's
        // own element, which a body read from the part's XML would not find.
        using var package = Open(blocks);
        var document = new DocumentParser(captureSources: true).ParseOwned(package);
        var paragraphs = document.Elements.Paragraphs().ToList();

        await Assert.That(string.Join(",", paragraphs.Select(_ => _.Source))).IsEqualTo("0,1,3,4");
        await Assert.That(paragraphs.All(_ => _.Runs.All(_ => _.Source != null))).IsTrue();
        await Assert.That(package.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(6);
    }

    [Test]
    [Arguments(1)]
    [Arguments(200)]
    [Arguments(BodyReader.StretchBytes)]
    public async Task Each_element_reads_as_the_part_tree_has_it(int stretchBytes)
    {
        // The SDK reads XML given it as a fragment as ISO Strict, which would read w:left as w:start and
        // fold w:tblLook's flags into its w:val: each stretch is loaded as a part is, which reads it as it
        // is.
        const string body = """
                            <w:p><w:pPr><w:ind w:left="720" w:right="360"/><w:jc w:val="left"/></w:pPr><w:r><w:tab/><w:t xml:space="preserve"> one  </w:t></w:r></w:p>
                            <w:bookmarkStart w:id="0" w:name="mark"/><w:bookmarkEnd w:id="0"/>
                            <w:tbl><w:tblPr><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                            <w:p><w:r><w:t>last</w:t></w:r></w:p>
                            <w:sectPr><w:textDirection w:val="lrTb"/></w:sectPr>
                            """;
        using var tree = Open(body);
        var expected = tree.MainDocumentPart!.Document!.Body!.ChildElements.Select(_ => _.OuterXml).ToList();
        using var package = Open(body);
        using var loader = new PartLoader();
        using var reader = new BodyReader(package.MainDocumentPart!, loader, stretchBytes);
        while (reader.ReadMore())
        {
        }

        await Assert.That(string.Join("\n", reader.Body.ChildElements.Select(_ => _.OuterXml))).IsEqualTo(string.Join("\n", expected));
        var indentation = reader.Body.Descendants<W.Indentation>().Single();
        await Assert.That(indentation.Left?.Value).IsEqualTo("720");
        await Assert.That(indentation.Start).IsNull();
        await Assert.That(reader.Body.Descendants<W.TableLook>().Single().FirstRow?.Value).IsTrue();
        await Assert.That(package.MainDocumentPart!.IsRootElementLoaded).IsFalse();
    }

    [Test]
    [Arguments(1, "1,2,3,4,5,6")]
    [Arguments(BodyReader.StretchBytes, "6")]
    public async Task A_stretch_ends_once_it_has_its_bytes(int stretchBytes, string counts)
    {
        // The document and body start tags come to more than a byte, so at one byte each stretch is a
        // single block, and the line breaks between blocks make no stretch of their own.
        using var package = Open(blocks);
        using var loader = new PartLoader();
        using var reader = new BodyReader(package.MainDocumentPart!, loader, stretchBytes);
        var read = new List<int>();
        while (reader.ReadMore())
        {
            read.Add(reader.Body.ChildElements.Count);
        }

        await Assert.That(string.Join(",", read)).IsEqualTo(counts);
    }

    [Test]
    public async Task The_outline_is_read_as_the_tree_has_it()
    {
        // Section properties in a paragraph's own w:pPr, a table cell's included, and the body's own; not
        // those a tracked change keeps of what was before.
        const string body = """
                            <w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:lastRenderedPageBreak/><w:t>one</w:t></w:r></w:p>
                            <w:p><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr><w:sectPr><w:pgSz w:w="1" w:h="1"/></w:sectPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>changed</w:t></w:r></w:p>
                            <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:lastRenderedPageBreak/><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                            <w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr></w:pPr></w:p>
                            <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:sectPrChange w:id="2" w:author="A"><w:sectPr><w:pgSz w:w="2" w:h="2"/></w:sectPr></w:sectPrChange></w:sectPr>
                            """;
        using var tree = Open(body, background: """<w:background w:color="FFEEDD"/>""");
        var document = tree.MainDocumentPart!.Document!;
        var expected = BodyOutline.Of(document, document.Body!);
        using var package = Open(body, background: """<w:background w:color="FFEEDD"/>""");
        using var loader = new PartLoader();
        var outline = BodyOutline.Read(package.MainDocumentPart!, loader, CancellationToken.None);

        await Assert.That(expected.Sections.Count).IsEqualTo(4);
        await Assert.That(string.Join("\n", outline.Sections.Select(_ => _.OuterXml))).IsEqualTo(string.Join("\n", expected.Sections.Select(_ => _.OuterXml)));
        await Assert.That(string.Join(",", outline.BlockSections.Select(_ => Index(outline, _)))).IsEqualTo("0,2");
        await Assert.That(string.Join(",", expected.BlockSections.Select(_ => Index(expected, _)))).IsEqualTo("0,2");
        await Assert.That(Index(outline, outline.BodySection!)).IsEqualTo(3);
        await Assert.That(outline.Background!.Color!.Value).IsEqualTo("FFEEDD");
        await Assert.That(outline.LastRenderedPageBreaks).IsEqualTo(2);
        await Assert.That(expected.LastRenderedPageBreaks).IsEqualTo(2);
        await Assert.That(package.MainDocumentPart!.IsRootElementLoaded).IsFalse();

        static int Index(BodyOutline outline, W.SectionProperties section) =>
            outline.Sections.ToList().IndexOf(section);
    }

    [Test]
    public async Task A_paragraph_sees_the_blocks_either_side_of_it_from_other_stretches()
    {
        // Two items of one list with auto spacing have none between them (AutoSpacingTests): the first
        // learns it by looking ahead, past a bookmark, at the second, and the second by looking back.
        const string numbering = """<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>""";
        const string item = """<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/></w:pPr>""";
        using var package = Open(
            $"""
             <w:p>{item}<w:r><w:t>one</w:t></w:r></w:p>
             <w:bookmarkStart w:id="0" w:name="between"/><w:bookmarkEnd w:id="0"/>
             <w:p>{item}<w:r><w:t>two</w:t></w:r></w:p>
             """,
            numbering: numbering);
        var paragraphs = Streamed().ParseOwned(package).Elements.Paragraphs().ToList();

        await Assert.That(paragraphs[0].Properties.SpacingBeforePoints).IsEqualTo(14);
        await Assert.That(paragraphs[0].Properties.SpacingAfterPoints).IsEqualTo(0);
        await Assert.That(paragraphs[1].Properties.SpacingBeforePoints).IsEqualTo(0);
        await Assert.That(paragraphs[1].Properties.SpacingAfterPoints).IsEqualTo(14);
    }

    [Test]
    public async Task A_section_break_carries_the_next_section_read_in_a_later_stretch()
    {
        const string body = """
                            <w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>portrait</w:t></w:r></w:p>
                            <w:p><w:r><w:t>landscape</w:t></w:r></w:p>
                            <w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>
                            """;
        using var package = Open(body);
        var document = Streamed().ParseOwned(package);
        var sectionBreak = document.Elements.OfType<SectionBreakElement>().Single();

        await Assert.That(document.PageSettings.WidthPoints).IsEqualTo(612);
        await Assert.That(sectionBreak.NewSectionSettings!.WidthPoints).IsEqualTo(792);
    }

    [Test]
    public async Task A_percentage_sized_anchor_takes_the_page_of_its_own_section()
    {
        // Half the page's width: the first section's portrait Letter page, whose break the anchor's
        // paragraph carries, then the landscape page of the section the body's own properties end.
        var body = $"""
                    <w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:drawing>{HalfPageWide(1)}</w:drawing></w:r></w:p>
                    <w:p><w:r><w:drawing>{HalfPageWide(2)}</w:drawing></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>
                    """;
        using var package = Open(body);
        var shapes = Streamed().ParseOwned(package).Elements.OfType<FloatingShapeElement>().ToList();

        await Assert.That(string.Join(",", shapes.Select(_ => _.WidthPoints))).IsEqualTo("306,396");

        static string HalfPageWide(int id) =>
            $"""
             <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
             <wp:simplePos x="0" y="0"/>
             <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
             <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
             <wp:extent cx="914400" cy="457200"/>
             <wp:wrapNone/>
             <wp:docPr id="{id}" name="Shape {id}"/>
             <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>
             <wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH>
             </wp:anchor>
             """;
    }

    [Test]
    public async Task A_comment_reaches_the_runs_of_later_stretches()
    {
        const string body = """
                            <w:p><w:r><w:t>before</w:t></w:r><w:commentRangeStart w:id="7"/><w:r><w:t>first</w:t></w:r></w:p>
                            <w:p><w:r><w:t>second</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:t>after</w:t></w:r></w:p>
                            """;
        using var package = Open(body, comments: """<w:comment w:id="7" w:author="A"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>""");
        var runs = Streamed().ParseOwned(package).Elements.Paragraphs().SelectMany(_ => _.Runs).ToList();

        await Assert.That(string.Join(" ", runs.Select(_ => $"{_.Text}:{_.Properties.CommentId}"))).IsEqualTo("before: first:7 second:7 after:");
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
        var document = Streamed().ParseOwned(package);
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
        var document = Streamed().ParseOwned(package);

        await Assert.That(string.Join(" | ", document.FieldCodes.Select(_ => $"{_.Instruction}={_.Result}"))).IsEqualTo("TITLE=Report | SUBJECT=Sales | AUTHOR=Ann");
    }

    [Test]
    public async Task A_part_with_no_body_has_none_to_parse()
    {
        var stream = new MemoryStream();
        using (var created = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            created.AddMainDocumentPart().Document = [with($"<w:document {namespaces}/>")];
        }

        stream.Position = 0;
        using var package = WordprocessingDocument.Open(stream, false);

        await Assert.That(() => Streamed().ParseOwned(package))
            .Throws<InvalidOperationException>()
            .WithMessage("Document has no body");
    }

    static WordprocessingDocument Open(string body, string? comments = null, string? numbering = null, string? background = null)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = [with($"<w:document {namespaces}>{background}<w:body>{body}</w:body></w:document>")];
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
