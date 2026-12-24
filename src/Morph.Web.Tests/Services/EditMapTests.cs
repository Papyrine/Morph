using static EditFixtures;

// Where a document's paragraphs are on its pages, which is what lets a click open the right one and
// an editor be laid exactly over it. The layout keeps where each line starts and how wide its text
// is; the box the text is set in is worked out from that and from what the lines stand in.
public class EditMapTests
{
    static (PagedDocument Document, DocumentOutline Outline, EditMap Map) Open(byte[] docx)
    {
        var document = PagedDocument.Open(docx, InputFormat.Docx, Sample.FontDirectory, traceSources: true);
        var outline = DocumentOutline.Read(docx);
        return (document, outline, document.Edits(outline));
    }

    [Test]
    public async Task EveryParagraph_HasABlock_TheWidthOfTheTextArea()
    {
        var (document, outline, map) = Open(Paragraphs);
        using var _ = document;
        var width = document.WidthPoints(0);

        await Assert.That(outline.Paragraphs.Count).IsEqualTo(3);
        var blocks = Enumerable.Range(0, 3).Select(index => map.Blocks(index).Single()).ToList();
        foreach (var block in blocks)
        {
            await Assert.That(block.Page).IsEqualTo(0);
            await Assert.That((double) block.Left).IsEqualTo(72).Within(0.01);
            await Assert.That((double) block.Right).IsEqualTo(width - 72).Within(0.01);
            await Assert.That(block.Lines.Count).IsEqualTo(1);
        }

        // Down the page, one after another.
        await Assert.That(blocks[0].Bottom).IsLessThanOrEqualTo(blocks[1].Top);
        await Assert.That(blocks[1].Bottom).IsLessThanOrEqualTo(blocks[2].Top);
    }

    [Test]
    public async Task At_IsTheParagraphUnderAPoint_AndNothingWhereThereIsNone()
    {
        var (document, _, map) = Open(Paragraphs);
        using var disposing = document;
        var second = map.Blocks(1).Single();

        // Blank paper beside a centred line is still the line's paragraph.
        await Assert.That(map.At(0, second.Left + 1, second.Top + 1)?.Paragraph).IsEqualTo(1);
        await Assert.That(map.At(0, second.Right - 1, second.Bottom - 1)?.Paragraph).IsEqualTo(1);
        await Assert.That(map.At(0, 10, second.Top + 1)).IsNull();
        await Assert.That(map.At(0, second.Left + 1, 5)).IsNull();
        await Assert.That(map.At(7, second.Left + 1, second.Top + 1)).IsNull();
    }

    // Two inches into the page, as wide as two and an inch tall
    static string Frame(int left) =>
        P($"""<w:framePr w:w="2880" w:h="1440" w:hRule="exact" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="{left}" w:y="1"/>""", R("Frame"));

    // Text beside a float ends at the margin, wherever the float has it start: counted from there, the
    // measure ran past the paper's edge.
    [Test]
    public async Task AParagraphBesideAFrame_IsBoxedToTheMargin()
    {
        var (document, _, map) = Open(Build(Frame(1) + P("", R("Two"), "<w:r><w:br/></w:r>", R("lines."))));
        using var disposing = document;
        var beside = map.Blocks(1).Single();

        await Assert.That((double) beside.Left).IsEqualTo(72 + 144).Within(0.1);
        await Assert.That((double) beside.Right).IsEqualTo(document.WidthPoints(0) - 72).Within(0.01);
    }

    // Text on both sides of a float is one paragraph as wide as its column, each side of a row a line of it
    [Test]
    public async Task AParagraphRoundAFrame_IsOneBlock()
    {
        var text = string.Join(' ', Enumerable.Range(1, 120).Select(_ => $"word{_}"));
        var (document, _, map) = Open(Build(Frame(2880) + P("", R(text))));
        using var disposing = document;
        var round = map.Blocks(1).Single();

        await Assert.That((double) round.Left).IsEqualTo(72).Within(0.01);
        await Assert.That((double) round.Right).IsEqualTo(document.WidthPoints(0) - 72).Within(0.01);
        await Assert.That(round.Lines[0].Y).IsEqualTo(round.Lines[1].Y);
        await Assert.That(document.Sources!.Lost).IsEqualTo(0);

        // Read as they are copied, the sides of a row in turn
        var layer = document.TextLayer(0);
        await Assert.That(layer.Text.ReplaceLineEndings(" ")).Contains(text);
    }

    [Test]
    public async Task AParagraphBesideAFloatingTable_IsBoxedToTheStripItWasSetIn()
    {
        // A 100pt table floated in a 300pt cell padded 5.4pt each side, keeping 36pt of text off its right
        // (rightFromText 720): the paragraph after it wraps in the strip between that and the cell's padded
        // right edge (CellFloatWrap). Read as padding, its start mirrored onto the right, and the box ended
        // at its widest line — here well short of the strip, so typing in it wrapped far too early.
        var (document, _, map) = Open(
            Build(
                "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/>" +
                "<w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
                "<w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"6000\" w:type=\"dxa\"/></w:tcPr>" +
                P("", R("Above the table.")) +
                "<w:tbl><w:tblPr><w:tblpPr w:leftFromText=\"0\" w:rightFromText=\"720\" w:vertAnchor=\"text\" w:tblpY=\"1\"/>" +
                "<w:tblW w:w=\"2000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
                "<w:tr><w:trPr><w:trHeight w:val=\"1440\" w:hRule=\"exact\"/></w:trPr><w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>" +
                P("", R("Table")) +
                "</w:tc></w:tr></w:tbl>" +
                P("", R("Beside the table,"), "<w:r><w:br/></w:r>", R("in two short lines.")) +
                "</w:tc></w:tr></w:tbl>" +
                P("", R("After."))));
        using var disposing = document;
        var above = map.Blocks(0).Single();
        var beside = map.Blocks(2).Single();

        await Assert.That(beside.Lines.Count).IsGreaterThan(1);
        await Assert.That((double) beside.Left).IsEqualTo(above.Left + 100 + 36).Within(0.01);
        await Assert.That((double) beside.Right).IsEqualTo(above.Right).Within(0.01);
    }

    // Text typed into a box until the box cuts it off is still where it was.
    [Test]
    public async Task ATextBoxThatCutsItsTextOff_KeepsItsBlocks()
    {
        // Lines of 12pt in 22.8pt of room: the second is cut, and the third is not shown
        const string lines = "<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/>";
        var (document, _, map) = Open(
            Build(
                P(
                    "",
                    "<w:r><w:drawing xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
                    "<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"5\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
                    "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:posOffset>0</wp:posOffset></wp:positionH>" +
                    "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>457200</wp:posOffset></wp:positionV>" +
                    "<wp:extent cx=\"2540000\" cy=\"381000\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"box\"/>" +
                    "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/>" +
                    "<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"2540000\" cy=\"381000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr>" +
                    "<wps:txbx><w:txbxContent>" +
                    P(lines, R("First in the box")) +
                    P(lines, R("Second in the box")) +
                    P(lines, R("Third in the box")) +
                    "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>")));
        using var disposing = document;

        await Assert.That(map.Blocks(1).Single().Lines.Count).IsEqualTo(1);
        await Assert.That(map.Blocks(2).Single().Top).IsGreaterThan(map.Blocks(1).Single().Top);
        await Assert.That(map.Blocks(3)).IsEmpty();
    }

    [Test]
    public async Task AnEmptyParagraph_HasABlockToo()
    {
        var (document, _, map) = Open(Build(P("", R("above")) + "<w:p/>" + P("", R("below"))));
        using var disposing = document;

        var empty = map.Blocks(1).Single();

        await Assert.That(empty.Height).IsGreaterThan(0);
        await Assert.That(map.At(0, empty.Left + 20, empty.Top + empty.Height / 2)?.Paragraph).IsEqualTo(1);
    }

    [Test]
    public async Task AnIndentedParagraph_IsBoxedFromWhereItsLinesStart()
    {
        var text = string.Join(' ', Enumerable.Repeat("An indented paragraph long enough to wrap onto a second line and a third.", 3));
        var (document, _, map) = Open(
            Build(
                P("<w:ind w:left=\"720\" w:right=\"1440\" w:firstLine=\"360\"/>", R(text)) +
                P("<w:ind w:left=\"720\" w:hanging=\"360\"/>", R(text))));
        using var disposing = document;
        var width = document.WidthPoints(0);

        var first = map.Blocks(0).Single();
        var hanging = map.Blocks(1).Single();

        await Assert.That(first.Lines.Count).IsGreaterThan(1);
        await Assert.That((double) first.Left).IsEqualTo(72 + 36).Within(0.01);
        await Assert.That((double) first.Right).IsEqualTo(width - 72 - 72).Within(0.01);
        await Assert.That((double) first.Indent).IsEqualTo(18).Within(0.01);
        await Assert.That((double) hanging.Left).IsEqualTo(72 + 36).Within(0.01);
        await Assert.That((double) hanging.Indent).IsEqualTo(-18).Within(0.01);
    }

    [Test]
    public async Task ACellsParagraph_IsBoxedByItsCell()
    {
        const string cell = "<w:tc><w:tcPr><w:tcW w:w=\"2880\" w:type=\"dxa\"/></w:tcPr>";
        var (document, outline, map) = Open(
            Build(
                P("", R("above")) +
                "<w:tbl><w:tblPr><w:tblW w:w=\"5760\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2880\"/><w:gridCol w:w=\"2880\"/></w:tblGrid><w:tr>" +
                cell + P("", R("left")) + "</w:tc>" +
                cell + P("<w:jc w:val=\"right\"/>", R("right")) + P("", R("under")) + "</w:tc>" +
                "</w:tr></w:tbl>" +
                P("", R("below"))));
        using var disposing = document;

        await Assert.That(outline.Paragraphs.Count).IsEqualTo(5);
        var left = map.Blocks(1).Single();
        var right = map.Blocks(2).Single();
        var under = map.Blocks(3).Single();

        // Two cells of two inches, side by side. The table has no table style, so Word gives its cells
        // 0.5pt sides (TableStyleParser.UnstyledCellPadding) with its border on the margin, and its lines
        // say so: text that starts half a point inside a cell's edge, and text that ends half a point
        // inside one.
        await Assert.That((double) left.Left).IsEqualTo(72.5).Within(0.01);
        await Assert.That((double) left.Width).IsEqualTo(143).Within(0.01);
        await Assert.That((double) right.Left).IsEqualTo(72 + 144 + 0.5).Within(0.01);
        await Assert.That((double) right.Width).IsEqualTo(143).Within(0.01);
        await Assert.That((double) under.Left).IsEqualTo(right.Left).Within(0.01);
        await Assert.That(map.At(0, right.Left + 2, right.Top + 2)?.Paragraph).IsEqualTo(2);
        await Assert.That(map.At(0, under.Left + 2, under.Top + 2)?.Paragraph).IsEqualTo(3);

        // The two paragraphs that are not one another's neighbours cannot be joined.
        await Assert.That(outline.Paragraphs[1].HasNext).IsFalse();
        await Assert.That(outline.Paragraphs[2].HasNext).IsTrue();
        await Assert.That(outline.Paragraphs[3].HasPrevious).IsTrue();
    }

    // A heading across the page, then a continuous break into three columns on the same page: the page
    // is the heading's section's (its header, footer, border and number, as Word has it), so the edit
    // box has to ask which columns stand where each paragraph is (LaidOutPage.ColumnsAt). Boxed from the
    // page's settings alone, one of the two came out the other's width — the heading three columns
    // narrow while the page reported the columns' section, the columns a page wide after it no longer
    // did, so typing in either wrapped where the page did not.
    [Test]
    public async Task OnAPageAContinuousBreakGivesNewColumns_EachParagraphIsBoxedInItsOwnColumns()
    {
        var text = string.Join(' ', Enumerable.Repeat("Column text that wraps in a narrow column.", 4));
        var (document, outline, map) = Open(
            Build(
                P("<w:sectPr><w:cols w:space=\"720\"/></w:sectPr>", R("A heading set across the whole width of the page.")) +
                P("", R(text)) +
                "<w:sectPr><w:type w:val=\"continuous\"/><w:cols w:num=\"3\" w:space=\"720\"/></w:sectPr>"));
        using var disposing = document;
        var width = document.WidthPoints(0);
        var column = (width - 144 - 2 * 36) / 3;

        await Assert.That(outline.Paragraphs.Count).IsEqualTo(2);
        var heading = map.Blocks(0).Single();
        var columns = map.Blocks(1)[0];

        await Assert.That(document.PageCount).IsEqualTo(1);
        await Assert.That((double) heading.Left).IsEqualTo(72).Within(0.01);
        await Assert.That((double) heading.Right).IsEqualTo(width - 72).Within(0.01);
        await Assert.That(columns.Lines.Count).IsGreaterThan(1);
        await Assert.That(columns.Top).IsGreaterThanOrEqualTo(heading.Bottom);
        await Assert.That((double) columns.Left).IsEqualTo(72).Within(0.01);
        await Assert.That((double) columns.Right).IsEqualTo(72 + column).Within(0.01);
    }

    // Whatever the document, a block's box holds its lines, a point on any of its lines is in it,
    // and the paragraph it names is one the file has.
    [Test]
    [Arguments("sample.docx")]
    [Arguments("corpus/tracked_changes.docx")]
    [Arguments("corpus/comments.docx")]
    [Arguments("corpus/align_mixed.docx")]
    [Arguments("corpus/table_of_contents.docx")]
    [Arguments("corpus/table_text_direction.docx")]
    [Arguments("corpus/header_footer.docx")]
    public async Task Blocks_HoldTheirLines(string file)
    {
        var (document, outline, map) = Open(await File.ReadAllBytesAsync(Path.Combine(AppContext.BaseDirectory, file)));
        using var disposing = document;

        var blocks = 0;
        for (var paragraph = 0; paragraph < outline.Paragraphs.Count; paragraph++)
        {
            foreach (var block in map.Blocks(paragraph))
            {
                blocks++;
                await Assert.That(block.Width).IsGreaterThan(0);
                await Assert.That(block.Height).IsGreaterThan(0);
                foreach (var line in block.Lines)
                {
                    await Assert.That(line.X + line.Width).IsLessThanOrEqualTo(block.Right + 0.01f);
                    await Assert.That(line.Y).IsGreaterThanOrEqualTo(block.Top - 0.01f);
                    var found = map.At(block.Page, line.X + line.Width / 2, line.Y + line.Height / 2);
                    await Assert.That(found).IsNotNull();
                }

                // What the script is given to show it can be written, whatever the paragraph holds.
                var session = new EditSession(1, outline.Paragraphs[paragraph], block, map);
                await Assert.That(session.Json(0, 0)).StartsWith("{\"v\":1,");
            }
        }

        await Assert.That(blocks).IsGreaterThan(0);
    }
}
