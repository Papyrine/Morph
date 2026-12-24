using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Preset shapes in Word and Excel files. Word 16's PDF of a page of them, floating, inline, in a group and
/// holding text, shows the outlines and shades PowerPoint draws (2026-12-24).
/// </summary>
public class WordPresetShapeTests
{
    const string namespaces =
        """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" """;

    const string extent = """<wp:extent cx="2540000" cy="1270000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>""";

    // A shape of 200 by 100pt
    static string Shape(string preset, string text = "") =>
        $"""
         <wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom>
         <a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>
         {text}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp>
         """;

    static string Graphic(string kind, string content) =>
        $"""<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/{kind}">{content}</a:graphicData></a:graphic>""";

    static string Inline(string kind, string content) =>
        $"""<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">{extent}<wp:docPr id="1" name="Shape"/><wp:cNvGraphicFramePr/>{Graphic(kind, content)}</wp:inline></w:drawing>""";

    static string Floating(string kind, string content) =>
        $"""
         <w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
         <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
         {extent}<wp:wrapNone/><wp:docPr id="1" name="Shape"/><wp:cNvGraphicFramePr/>{Graphic(kind, content)}</wp:anchor></w:drawing>
         """;

    static ParsedDocument Parse(string drawing)
    {
        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            document.AddMainDocumentPart().Document = [with($"<w:document {namespaces}><w:body><w:p><w:r>{drawing}</w:r></w:p></w:body></w:document>")];
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

    static List<FloatingShapeElement> Drawn(ParsedDocument document) =>
    [
        .. new Fragmenter(LayoutTestFonts.Measurer, document.Compatibility)
            .Layout(document.Elements, document.PageSettings)
            .Pages[0].Items.OfType<PlacedShape>().Select(_ => _.Shape)
    ];

    const string paragraphs = "<wps:txbx><w:txbxContent><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:txbxContent></wps:txbx>";

    static async Task IsACan(IEnumerable<(string? Fill, bool Stroked)> parts) =>
        await Assert.That(parts).IsEquivalentTo(
        [
            ("4472C4", false),
            ("8FAADC", false),
            (null, true)
        ]);

    [Test]
    public async Task A_floating_shape_is_painted_in_its_parts() =>
        await IsACan(Drawn(Parse(Floating("wordprocessingShape", Shape("can")))).Select(_ => (_.FillColorHex, _.LineColorHex != null)));

    [Test]
    public async Task A_shape_of_a_floating_group_is_painted_in_its_parts()
    {
        const string group = """<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm></wpg:grpSpPr>""";

        await IsACan(Drawn(Parse(Floating("wordprocessingGroup", $"<wpg:wgp>{group}{Shape("can")}</wpg:wgp>"))).Select(_ => (_.FillColorHex, _.LineColorHex != null)));
    }

    // A lone inline shape, and one of an inline group
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task An_inline_shape_is_painted_in_its_parts(bool grouped)
    {
        const string group = """<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm></wpg:grpSpPr>""";
        var drawing = grouped
            ? Inline("wordprocessingGroup", $"<wpg:wgp>{group}{Shape("can")}</wpg:wgp>")
            : Inline("wordprocessingShape", Shape("can"));

        var shapes = Parse(drawing).Elements.Paragraphs().Runs().Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!.Shapes;

        await IsACan(shapes.Select(_ => (_.FillColorHex, _.LineWidthEmu > 0)));
    }

    // Word 16 rounds the corners of a square its group stretches to twice its width as those of a shape that
    // wide (2026-12-24): a sixth of the shorter side each way
    [Test]
    public async Task A_shape_of_a_stretched_inline_group_keeps_its_corners_round()
    {
        const string group = """<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/></a:xfrm></wpg:grpSpPr>""";
        var square = Shape("roundRect").Replace("cx=\"2540000\"", "cx=\"1270000\"");

        var shapes = Parse(Inline("wordprocessingGroup", $"<wpg:wgp>{group}{square}</wpg:wgp>")).Elements.Paragraphs().Runs()
            .Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!.Shapes;
        var outline = shapes.Single().Subpaths!.Single();

        await Assert.That(200 * outline.Where(_ => _.Y < 1e-9).Min(_ => _.X)).IsEqualTo(100 / 6.0).Within(0.01);
        await Assert.That(100 * outline.Where(_ => _.X < 1e-9).Min(_ => _.Y)).IsEqualTo(100 / 6.0).Within(0.01);
    }

    // Word's box of more than one paragraph was a rectangle whatever its shape, its text in the corner. Half
    // of its 1pt line is inside the box, and the text clear of that too.
    [Test]
    public async Task A_text_box_takes_its_shapes_outline_and_text_rectangle()
    {
        var box = Parse(Floating("wordprocessingShape", Shape("rightArrow", paragraphs))).Elements.OfType<FloatingTextBoxElement>().Single();

        await Assert.That(box.Subpaths![0]).Contains((0.75, 0.25));
        await Assert.That(box.Insets).IsEqualTo(new WordArtInsets(0.5, 25.5, 25.5, 25.5));

        var can = Parse(Floating("wordprocessingShape", Shape("can", paragraphs))).Elements.OfType<FloatingTextBoxElement>().Single();

        await Assert.That(can.Layers).Count().IsEqualTo(3);
    }

    // simple-corporate-yellow-standard-invoice's LOGO stands in a flowChartDocument, whose foot is a wave:
    // Excel centres it in the 80% above that.
    [Test]
    public async Task A_sheets_shape_takes_its_presets_outline_and_text_rectangle()
    {
        await using var stream = File.OpenRead(ProjectFiles.ProjectDirectory + "Inputs" + "excel" + "simple-corporate-yellow-standard-invoice" + "input.xlsx");
        var logo = ExcelConverter.Parse(stream, null, ProjectFonts.Directory, useLetterPageSize: false, onePagePerSheet: false)
            .Elements.OfType<FloatingTextBoxElement>().Single(_ => _.Subpaths != null);

        await Assert.That(logo.Subpaths![0].Count).IsGreaterThan(20);
        await Assert.That((logo.Insets.Bottom - logo.Insets.Top) / logo.HeightPoints).IsEqualTo(1 - 17322 / 21600.0).Within(1e-6);
    }

    // A float anchored in a table cell is copied to its cell's place; the copy lost that its outline is open,
    // and drew the line closed.
    [Test]
    public async Task A_shape_moved_to_its_cell_keeps_its_outline_open()
    {
        var shape = new FloatingShapeElement
        {
            WidthPoints = 10,
            HeightPoints = 10,
            HorizontalAnchor = HorizontalAnchor.Column,
            VerticalAnchor = VerticalAnchor.Paragraph,
            OpenOutline = true,
            Layers = PresetShapeGeometry.TryBuildLayers(
                new()
                {
                    Preset = A.ShapeTypeValues.Can
                },
                10,
                10)
        };

        var moved = shape.WithAbsolutePosition(20, 30);

        await Assert.That(moved.OpenOutline).IsTrue();
        await Assert.That(moved.Layers).Count().IsEqualTo(3);
        await Assert.That(moved.HorizontalPositionPoints).IsEqualTo(20);
    }
}
