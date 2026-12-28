/// <summary>
/// A legacy VML text box: a <c>w:pict</c> holding a <c>v:shape</c> with a <c>v:textbox</c> and no DrawingML
/// twin in an <c>mc:AlternateContent</c>, as Word 2007 writes it, and later Words saving in Word 97-2003
/// compatibility mode. Its text was dropped. It is now read as a text box, placed by the shape's CSS style,
/// framed and filled as VML says.
/// </summary>
public class VmlTextBoxTests
{
    const string namespaces =
        """xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" """;

    static string Box(string style, string text, string attributes = "", string textBoxAttributes = "") =>
        $"""<v:shape id="tb" type="#_x0000_t202" style="{style}"{attributes}><v:textbox{textBoxAttributes}><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>""";

    static List<FloatingTextBoxElement> TextBoxes(string body)
    {
        using var stream = Package(body);
        return [.. new DocumentParser().Parse(stream).Elements.OfType<FloatingTextBoxElement>()];
    }

    static MemoryStream Package(string body)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write(
                $"""
                 <w:document {namespaces}><w:body>{body}
                 <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
                 </w:body></w:document>
                 """);
        }

        stream.Position = 0;
        return stream;
    }

    static string Text(FloatingTextBoxElement box) =>
        string.Concat(box.Content.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Select(_ => _.Text));

    [Test]
    [Arguments(" strokeweight=\"12pt\"", 6)]
    [Arguments(" strokeweight=\"0.75pt\"", 0.375)]
    [Arguments(" stroked=\"f\" strokeweight=\"12pt\"", 0)]
    public async Task Half_its_line_moves_its_text(string line, double expected)
    {
        var box = TextBoxes($"<w:p><w:r><w:pict>{Box("position:absolute;margin-left:50pt;margin-top:100pt;width:200pt;height:60pt", "Inside", line)}</w:pict></w:r></w:p>").Single();

        await Assert.That(box.Insets).IsEqualTo(new(7.2 + expected, 3.6 + expected, 7.2 + expected, 3.6 + expected));
    }

    [Test]
    public async Task An_absolutely_positioned_box_floats_where_its_style_says()
    {
        var boxes = TextBoxes(
            $"<w:p><w:r><w:t>Before</w:t></w:r><w:r><w:pict>{Box("position:absolute;margin-left:50pt;margin-top:200pt;width:200pt;height:60pt;z-index:1", "Inside", " strokecolor=\"#ff0000\" strokeweight=\"2pt\" fillcolor=\"#ffff00\"")}</w:pict></w:r></w:p>");

        await Assert.That(boxes.Count).IsEqualTo(1);
        var box = boxes[0];
        await Assert.That(Text(box)).IsEqualTo("Inside");
        await Assert.That(box.WidthPoints).IsEqualTo(200);
        await Assert.That(box.HeightPoints).IsEqualTo(60);
        await Assert.That(box.HorizontalPositionPoints).IsEqualTo(50);
        await Assert.That(box.VerticalPositionPoints).IsEqualTo(200);
        await Assert.That(box.HorizontalAnchor).IsEqualTo(HorizontalAnchor.Column);
        await Assert.That(box.VerticalAnchor).IsEqualTo(VerticalAnchor.Paragraph);
        await Assert.That(box.LineWidthPoints).IsEqualTo(2);
        await Assert.That(box.LineColorHex).IsNotNull();
        await Assert.That(box.BackgroundColorHex).IsNotNull();
    }

    [Test]
    [Arguments("NaNpt")]
    [Arguments("Infinitypt")]
    [Arguments("-20pt")]
    public async Task A_box_whose_width_is_none_is_not_read(string width) =>
        await Assert.That(TextBoxes($"<w:p><w:r><w:pict>{Box($"position:absolute;width:{width};height:60pt", "Inside")}</w:pict></w:r></w:p>")).IsEmpty();

    // Without position:absolute the box stands in the flow, as an inline DrawingML text box does.
    [Test]
    public async Task A_box_without_absolute_position_stands_in_the_flow()
    {
        var boxes = TextBoxes(
            $"<w:p><w:r><w:pict>{Box("width:200pt;height:40pt", "Inline", textBoxAttributes: " inset=\"0,0,0,0\"")}</w:pict></w:r></w:p>");

        await Assert.That(boxes.Count).IsEqualTo(1);
        await Assert.That(boxes[0].WrapType).IsEqualTo(WrapType.TopAndBottom);
        await Assert.That(boxes[0].HorizontalPositionPoints).IsEqualTo(0);
        await Assert.That(boxes[0].Insets.Left).IsEqualTo(0.375).Because("half its line counts");
    }

    // A 2010+ document writes the box twice: DrawingML in mc:Choice, VML in mc:Fallback. The VML is not
    // read a second time.
    [Test]
    public async Task The_fallback_of_a_drawing_is_not_read()
    {
        var drawing =
            """
            <w:drawing><wp:inline><wp:extent cx="2540000" cy="508000"/><wp:docPr id="1" name="tb"/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="508000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>Once</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>
            """;
        var body =
            $"""
             <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps">{drawing}</mc:Choice><mc:Fallback><w:pict>{Box("width:200pt;height:40pt", "Once")}</w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>
             """;

        // The drawing (an inline one-line box, which the parser reads as WordArt) carries the text, once.
        await Assert.That(TextBoxes(body).Count(_ => Text(_) == "Once")).IsEqualTo(0);
        using var stream = Package(body);
        var markdown = DocumentConverter.ConvertToMarkdown(stream);
        await Assert.That(markdown.Split("Once").Length - 1).IsEqualTo(1);
    }

    // v-text-anchor is written in the shape's style, not the v:textbox's.
    [Test]
    public async Task The_shapes_text_anchor_aligns_the_text()
    {
        var boxes = TextBoxes(
            $"<w:p><w:r><w:pict>{Box("width:200pt;height:100pt;v-text-anchor:middle", "Middle")}{Box("width:200pt;height:100pt;v-text-anchor:bottom-center", "Bottom")}</w:pict></w:r></w:p>");

        await Assert.That(boxes.Count).IsEqualTo(2);
        await Assert.That(boxes[0].VerticalAlignment).IsEqualTo(CellVerticalAlignment.Center);
        await Assert.That(boxes[1].VerticalAlignment).IsEqualTo(CellVerticalAlignment.Bottom);
    }

    // A VML box keeps its size unless its v:textbox says mso-fit-shape-to-text.
    [Test]
    public async Task Only_a_box_that_says_so_fits_its_text()
    {
        var boxes = TextBoxes(
            $"<w:p><w:r><w:pict>{Box("width:200pt;height:40pt", "Fixed")}{Box("width:200pt;height:40pt", "Fits", textBoxAttributes: " style=\"mso-fit-shape-to-text:t\"")}</w:pict></w:r></w:p>");

        await Assert.That(boxes.Count).IsEqualTo(2);
        await Assert.That(boxes[0].FitsText).IsFalse();
        await Assert.That(boxes[1].FitsText).IsTrue();
    }

    // One of a fixed size shows its text inside its text rectangle alone, and text with no room starts at its top
    // whatever the box is anchored by (Word 16's XPS, 2026-12-28, modes 12 and 15).
    [Test]
    [Arguments("v-text-anchor:middle", "", true)]
    [Arguments("v-text-anchor:bottom", "", true)]
    [Arguments("v-text-anchor:middle", " style=\"mso-fit-shape-to-text:t\"", false)]
    public async Task Text_with_no_room_starts_at_the_top_and_is_cut(string anchor, string fit, bool isCut)
    {
        const string line = "<w:p><w:r><w:t>Line</w:t></w:r></w:p>";
        var box = Box($"position:absolute;margin-left:50pt;margin-top:100pt;width:200pt;height:40pt;{anchor}", "Line", textBoxAttributes: fit)
            .Replace("</w:txbxContent>", $"{line}{line}{line}{line}</w:txbxContent>");
        using var stream = Package($"<w:p><w:r><w:pict>{box}</w:pict></w:r></w:p>");
        var page = TextBoxProbe.Layout(new DocumentParser().Parse(stream))[0];
        var cut = page.Items.OfType<PlacedClipGroup>().SingleOrDefault();
        var first = TextBoxProbe.Lines(page).First(_ => _.Text == "Line").Baseline;

        // The paragraph the box hangs from stands at the page's top margin
        await Assert.That(first).IsBetween(172 + 3.6f + 5, 172 + 3.6f + 14);
        await Assert.That(cut != null).IsEqualTo(isCut);
        if (cut != null)
        {
            await Assert.That(cut.Y).IsEqualTo(172 + 3.6f).Within(0.5f);
            await Assert.That(cut.Height).IsEqualTo(40 - 7.2f).Within(1);
        }
    }

    // The outline comes from v:stroke, then the shape, then its v:shapetype.
    [Test]
    public async Task The_outline_follows_the_stroke_and_the_shapetype()
    {
        var boxes = TextBoxes(
            $"""
             <w:p><w:r><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" stroked="f" path="m,l,21600r21600,l21600,xe"/>{Box("width:200pt;height:40pt", "Unstroked")}</w:pict></w:r></w:p>
             <w:p><w:r><w:pict><v:shape id="s2" style="width:200pt;height:40pt"><v:stroke color="#ff0000" weight="3pt"/><v:textbox><w:txbxContent><w:p><w:r><w:t>Stroked</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>
             """);

        await Assert.That(boxes.Count).IsEqualTo(2);
        await Assert.That(boxes[0].LineColorHex).IsNull();
        await Assert.That(boxes[0].LineWidthPoints).IsEqualTo(0);
        await Assert.That(boxes[1].LineColorHex).IsEqualTo(HtmlParser.NormalizeColor("#ff0000"));
        await Assert.That(boxes[1].LineWidthPoints).IsEqualTo(3);
    }

    // Word draws neither a hidden shape nor its text, nor anything in a hidden group.
    [Test]
    public async Task A_hidden_box_is_not_read()
    {
        var boxes = TextBoxes(
            $"""
             <w:p><w:r><w:pict>{Box("width:200pt;height:40pt;visibility:hidden", "Hidden")}</w:pict></w:r></w:p>
             <w:p><w:r><w:pict><v:group style="position:absolute;width:400pt;height:100pt;visibility:hidden" coordsize="4000,1000">{Box("position:absolute;left:0;top:0;width:2000;height:500", "InHiddenGroup")}</v:group></w:pict></w:r></w:p>
             """);

        await Assert.That(boxes.Count).IsEqualTo(0);
    }

    // A centred group is centred by its own width, and the box then placed inside it: a 400pt group in
    // the 468pt column (12240 twips less two 1440 margins) starts 34pt in, so the box 100pt into it at 134pt.
    [Test]
    public async Task An_aligned_group_is_aligned_by_the_groups_size()
    {
        var boxes = TextBoxes(
            $"""
             <w:p><w:r><w:pict><v:group style="position:absolute;width:400pt;height:100pt;mso-position-horizontal:center;z-index:1" coordorigin="0,0" coordsize="4000,1000">{Box("position:absolute;left:1000;top:0;width:2000;height:500", "Centred")}</v:group></w:pict></w:r></w:p>
             """);

        await Assert.That(boxes.Count).IsEqualTo(1);
        await Assert.That(boxes[0].HorizontalPositionPoints).IsEqualTo(134);
    }

    // A box in a v:group is placed in the group's coordinate space: the group is 400pt wide over 4000
    // units, so the box at left 1000 is 100pt into the group, which floats 20pt into the column.
    [Test]
    public async Task A_box_in_a_group_is_placed_in_the_groups_coordinates()
    {
        var boxes = TextBoxes(
            """
            <w:p><w:r><w:pict><v:group style="position:absolute;margin-left:20pt;margin-top:0;width:400pt;height:100pt;z-index:1" coordorigin="0,0" coordsize="4000,1000">
            <v:rect style="position:absolute;left:0;top:0;width:4000;height:1000"/>
            <v:shape type="#_x0000_t202" style="position:absolute;left:1000;top:0;width:2000;height:500"><v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>Grouped</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>
            </v:group></w:pict></w:r></w:p>
            """);

        await Assert.That(boxes.Count).IsEqualTo(1);
        await Assert.That(boxes[0].HorizontalPositionPoints).IsEqualTo(120);
        await Assert.That(boxes[0].WidthPoints).IsEqualTo(200);
        await Assert.That(boxes[0].HeightPoints).IsEqualTo(50);
    }
}
