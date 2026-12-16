using DocumentFormat.OpenXml.Drawing.Wordprocessing;

/// <summary>
/// <c>wp14:sizeRelH</c> / <c>wp14:sizeRelV</c>: an anchor sized as a fraction of the page or of a
/// margin. Word takes the size from the page the object lands on, and the <c>wp:extent</c> beside it
/// is only what that came to when the file was saved.
///
/// Word-probed 2026-10-11 (<c>_probe_pctsize2</c>): rectangles each declared 72x36pt on a Letter page
/// with margins left 90, right 54, top 108 and bottom 72, one relative size apiece, measured off
/// Word's page. The cases below are the probe's.
/// </summary>
public class RelativeSizeTests
{
    const string wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    const string wp14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";

    static readonly PageSettings page = new()
    {
        WidthPoints = 612,
        HeightPoints = 792,
        MarginLeft = 90,
        MarginRight = 54,
        MarginTop = 108,
        MarginBottom = 72
    };

    static (double Width, double Height) Fold(string relativeSize, string effect = "")
    {
        Anchor anchor =
        [
            with(
                $"""
                 <wp:anchor xmlns:wp="{wp}" xmlns:wp14="{wp14}" behindDoc="1" simplePos="0" relativeHeight="0" allowOverlap="1" layoutInCell="1" distT="0" distB="0" distL="0" distR="0">
                   <wp:extent cx="914400" cy="457200"/>
                   {effect}
                   {relativeSize}
                 </wp:anchor>
                 """)
        ];
        // The fold walks a part's content for the anchors in it.
        new DocumentFormat.OpenXml.Wordprocessing.Drawing(anchor).FoldRelativeSizes(page);
        return (anchor.Extent!.Cx!.Value / 12700.0, anchor.Extent.Cy!.Value / 12700.0);
    }

    static string Horizontal(string relativeFrom, int thousandths) =>
        $"""<wp14:sizeRelH relativeFrom="{relativeFrom}"><wp14:pctWidth>{thousandths}</wp14:pctWidth></wp14:sizeRelH>""";

    static string Vertical(string relativeFrom, int thousandths) =>
        $"""<wp14:sizeRelV relativeFrom="{relativeFrom}"><wp14:pctHeight>{thousandths}</wp14:pctHeight></wp14:sizeRelV>""";

    [Test]
    [Arguments("page", 50000, 306.0)]
    [Arguments("margin", 50000, 234.0)]
    [Arguments("leftMargin", 100000, 90.0)]
    [Arguments("rightMargin", 100000, 54.0)]
    // On the first page Word measured the inside margin as the right one and the outside as the left.
    [Arguments("insideMargin", 100000, 54.0)]
    [Arguments("outsideMargin", 100000, 90.0)]
    public async Task A_relative_width_replaces_the_extent(string relativeFrom, int thousandths, double expected)
    {
        var (width, height) = Fold(Horizontal(relativeFrom, thousandths));

        await Assert.That(width).IsEqualTo(expected).Within(0.01);
        await Assert.That(height).IsEqualTo(36);
    }

    [Test]
    [Arguments("page", 10000, 79.2)]
    [Arguments("margin", 10000, 61.2)]
    [Arguments("topMargin", 50000, 54.0)]
    [Arguments("bottomMargin", 50000, 36.0)]
    // Vertically both came to half the TOP margin.
    [Arguments("insideMargin", 50000, 54.0)]
    [Arguments("outsideMargin", 50000, 54.0)]
    public async Task A_relative_height_replaces_the_extent(string relativeFrom, int thousandths, double expected)
    {
        var (width, height) = Fold(Vertical(relativeFrom, thousandths));

        await Assert.That(height).IsEqualTo(expected).Within(0.01);
        await Assert.That(width).IsEqualTo(72);
    }

    // The percentage sizes the object with its effects, so the extent is what is left of it: menus/08's
    // full-page picture has a 1.5pt effect extent on its right and foot, and Word draws it 790.5pt wide
    // on its 792pt landscape page. Each edge here is different, so that both of an axis's count.
    [Test]
    public async Task The_effect_extent_comes_out_of_a_relative_size()
    {
        var (width, height) = Fold(
            Horizontal("page", 100000) + Vertical("page", 100000),
            """<wp:effectExtent l="12700" t="6350" r="19050" b="25400"/>""");

        await Assert.That(width).IsEqualTo(612 - 1 - 1.5).Within(0.01);
        await Assert.That(height).IsEqualTo(792 - 0.5 - 2).Within(0.01);
    }

    // The probe's rectangles as Word wrote them: each shape's own a:xfrm keeps the 72x36pt it was
    // declared, and only the anchor's extent is sized from the page, so the shape takes its size from
    // the extent. Behind the text both of the parse's sweeps over a drawing read the shape, and the
    // copy sized from the a:xfrm was not the folded one's twin, so it stood beside it.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_rectangle_takes_its_size_from_the_page_not_its_own_transform(bool behindText)
    {
        var document = ParseAnchored(behindText, "", Horizontal("page", 50000) + Vertical("margin", 10000));
        var shape = document.Elements.OfType<FloatingShapeElement>().Single();

        await Assert.That(shape.WidthPoints).IsEqualTo(306).Within(0.01);
        await Assert.That(shape.HeightPoints).IsEqualTo(61.2).Within(0.01);
    }

    // In front of the text a text box is read from its anchor alone; behind it, from the shape.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task A_text_box_takes_its_size_from_the_page_not_its_own_transform(bool behindText)
    {
        // Two paragraphs: an unwarped box of one is read as a line of WordArt, which takes the
        // anchor's extent anyway.
        const string text = "<wps:txbx><w:txbxContent><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:txbxContent></wps:txbx>";
        var document = ParseAnchored(behindText, text, Horizontal("page", 50000) + Vertical("margin", 10000));
        var box = document.Elements.OfType<FloatingTextBoxElement>().Single();

        await Assert.That(box.WidthPoints).IsEqualTo(306).Within(0.01);
        await Assert.That(box.HeightPoints).IsEqualTo(61.2).Within(0.01);
    }

    // A filled rectangle 72x36pt anchored at the page's corner, on the probe's page.
    static ParsedDocument ParseAnchored(bool behindText, string text, string relativeSize)
    {
        var body =
            $"""
             <w:p><w:r><w:drawing>
             <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="{(behindText ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1">
             <wp:simplePos x="0" y="0"/>
             <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
             <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
             <wp:extent cx="914400" cy="457200"/>
             <wp:effectExtent l="0" t="0" r="0" b="0"/>
             <wp:wrapNone/>
             <wp:docPr id="1" name="Rectangle 1"/>
             <wp:cNvGraphicFramePr/>
             <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
             <wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></wps:spPr>{text}<wps:bodyPr/></wps:wsp>
             </a:graphicData></a:graphic>
             {relativeSize}
             </wp:anchor>
             </w:drawing></w:r></w:p>
             <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2160" w:right="1080" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
             """;
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            package.AddMainDocumentPart().Document = new(
                $"""
                 <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="{wp}" xmlns:wp14="{wp14}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                 <w:body>{body}</w:body>
                 </w:document>
                 """);
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    // Word writes <wp14:pctWidth>0</wp14:pctWidth> for an object that is not sized relatively.
    [Test]
    public async Task A_zero_percentage_leaves_the_extent()
    {
        var (width, height) = Fold(Horizontal("page", 0) + Vertical("page", 0));

        await Assert.That(width).IsEqualTo(72);
        await Assert.That(height).IsEqualTo(36);
    }

    // cover-letters/09's sidebar group is declared 257.6 x 792pt - 42% by 100% of the Letter page it
    // was drawn for - and stands on an A4 page, which Word fills to the foot.
    [Test]
    public async Task A_full_height_group_reaches_the_foot_of_a_taller_page()
    {
        var path = ProjectFiles.ProjectDirectory + "Inputs" + "word" + "cover-letters" + "09" + "input.docx";
        await using var stream = File.OpenRead(path);
        var document = new DocumentParser().Parse(stream);

        var shapes = document.Elements.OfType<FloatingShapeElement>().ToList();
        var bottom = shapes.Max(_ => _.VerticalPositionPoints + _.HeightPoints);
        var right = shapes.Max(_ => _.HorizontalPositionPoints + _.WidthPoints);
        var top = shapes.Min(_ => _.VerticalPositionPoints);

        await Assert.That(bottom - top).IsEqualTo(document.PageSettings.HeightPoints).Within(0.5);
        await Assert.That(right).IsEqualTo(document.PageSettings.WidthPoints * 0.42).Within(0.5);
    }
}
