/// <summary>
/// In compatibility modes 14 and 15 Word lays an inline picture, shape or group turned into
/// [45°, 135°) or [225°, 315°) out with its width and height swapped, drawing it at its own size in the
/// middle of that box; never on its turned bounding box, and not at all in mode 12 or when no mode is
/// declared. Word-probed on <c>_probe_inlinerot</c> (Word 16, 2026-12-15): a 144x36pt drawing between
/// "X" and "Y" in Arial 12, read off Word's XPS. Each test lays out one paragraph per turn and compares
/// it with the same drawing unturned.
/// </summary>
public class QuarterTurnedInlineTests
{
    // A 1x1 PNG.
    static readonly byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");

    const int emu = 12700;

    [Test]
    [Arguments("shape")]
    [Arguments("group")]
    [Arguments("picture")]
    public async Task A_drawing_turned_a_quarter_takes_its_height_across_and_its_width_down(string kind)
    {
        var (straight, turned) = Lines(kind, 15, 0, 90);

        // Word: "Y" 108pt nearer and the line 108pt taller.
        await Assert.That(Y(straight).X - Y(turned).X).IsEqualTo(108f).Within(0.01f);
        await Assert.That(turned.Height - straight.Height).IsEqualTo(108f).Within(0.01f);
    }

    [Test]
    [Arguments(46)]
    [Arguments(134)]
    [Arguments(225)]
    [Arguments(270)]
    [Arguments(-90)]
    public async Task Every_turn_nearer_upright_than_level_swaps(int degrees)
    {
        var (straight, turned) = Lines("shape", 15, 0, degrees);

        await Assert.That(Y(straight).X - Y(turned).X).IsEqualTo(108f).Within(0.01f);
    }

    [Test]
    [Arguments(30)]
    [Arguments(44)]
    [Arguments(136)]
    [Arguments(200)]
    public async Task A_turn_nearer_level_keeps_the_drawings_own_box(int degrees)
    {
        // Word: at 30° the turned bounds are 142.7 x 103.2, yet the line is as at 0°.
        var (straight, turned) = Lines("shape", 15, 0, degrees);

        await Assert.That(Y(turned).X).IsEqualTo(Y(straight).X).Within(0.01f);
        await Assert.That(turned.Height).IsEqualTo(straight.Height).Within(0.01f);
    }

    [Test]
    public async Task The_drawing_keeps_its_own_size_in_the_middle_of_the_swapped_box()
    {
        var (_, turned) = Lines("group", 15, 0, 90);
        var image = turned.Images.Single();
        var boxLeft = X(turned).X + X(turned).Width;

        // Word: the 36pt box holds the 144x36 drawing turned upright, its foot on the baseline. The text before it
        // is drawn to a whole pixel, and the drawing stands where the text's widths add up to.
        await Assert.That(image.Width).IsEqualTo(144f).Within(0.01f);
        await Assert.That(image.X + image.Width / 2).IsEqualTo(boxLeft + 18f).Within(0.31f);
        await Assert.That(image.Y + image.Height / 2).IsEqualTo(turned.Baseline - 72f).Within(0.01f);
    }

    [Test]
    [Arguments(14)]
    [Arguments(12)]
    [Arguments(null)]
    public async Task Mode_14_swaps_too_mode_12_and_no_mode_do_not(int? mode)
    {
        var (straight, turned) = Lines("shape", mode, 0, 90);

        var swapped = Y(straight).X - Y(turned).X > 100;
        await Assert.That(swapped).IsEqualTo(mode == 14);
    }

    static PlacedRun X(PlacedLine line) => line.Runs.Single(_ => _.Text.EndsWith('X'));

    static PlacedRun Y(PlacedLine line) => line.Runs.Single(_ => _.Text == "Y");

    // Two paragraphs, the same 144x36pt drawing turned by each angle, laid out in the given mode.
    static (PlacedLine First, PlacedLine Second) Lines(string kind, int? mode, int firstDegrees, int secondDegrees)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var imagePart = main.AddImagePart(ImagePartType.Png);
            using (var target = imagePart.GetStream(FileMode.Create))
            {
                target.Write(png);
            }

            var imageId = main.GetIdOfPart(imagePart);
            var body = Paragraph(kind, firstDegrees, imageId, 1) + Paragraph(kind, secondDegrees, imageId, 2);
            main.Document = new(
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
                "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" " +
                "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
                $"<w:body>{body}<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
            if (mode is { } declared)
            {
                main.AddNewPart<DocumentSettingsPart>().Settings = new(
                    "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:compat>" +
                    $"<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{declared}\"/>" +
                    "</w:compat></w:settings>");
            }
        }

        stream.Position = 0;
        var parsed = new DocumentParser().Parse(stream);
        var items = new Fragmenter(LayoutTestFonts.Measurer, parsed.Compatibility)
            .Layout(parsed.Elements, parsed.PageSettings)
            .Pages[0]
            .Items;
        // A turned picture is drawn from a clip group beside its line; the line keeps its text.
        var lines = items
            .OfType<PlacedLine>()
            .Where(_ => _.Runs.Any(run => run.Text == "Y"))
            .ToList();
        return (lines[0], lines[1]);
    }

    static string Paragraph(string kind, int degrees, string imageId, int identifier)
    {
        const string runProperties = "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"24\"/></w:rPr>";
        var rotation = degrees == 0 ? "" : $" rot=\"{degrees * 60000}\"";
        var size = $"<a:off x=\"0\" y=\"0\"/><a:ext cx=\"{144 * emu}\" cy=\"{36 * emu}\"/>";
        const string rectangle = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>";
        var graphic = kind switch
        {
            "shape" => "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
                       $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm{rotation}>{size}</a:xfrm>{rectangle}</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData>",
            "group" => "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp><wpg:cNvGrpSpPr/>" +
                       $"<wpg:grpSpPr><a:xfrm{rotation}>{size}<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{144 * emu}\" cy=\"{36 * emu}\"/></a:xfrm></wpg:grpSpPr>" +
                       $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm>{size}</a:xfrm>{rectangle}</wps:spPr><wps:bodyPr/></wps:wsp></wpg:wgp></a:graphicData>",
            _ => "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
                 $"<pic:nvPicPr><pic:cNvPr id=\"{identifier + 100}\" name=\"Picture\"/><pic:cNvPicPr/></pic:nvPicPr>" +
                 $"<pic:blipFill><a:blip r:embed=\"{imageId}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
                 $"<pic:spPr><a:xfrm{rotation}>{size}</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>"
        };
        return "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" +
               $"<w:r>{runProperties}<w:t xml:space=\"preserve\">A X</w:t></w:r>" +
               "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
               $"<wp:extent cx=\"{144 * emu}\" cy=\"{36 * emu}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>" +
               $"<wp:docPr id=\"{identifier}\" name=\"Drawing {identifier}\"/><wp:cNvGraphicFramePr/>" +
               $"<a:graphic>{graphic}</a:graphic></wp:inline></w:drawing></w:r>" +
               $"<w:r>{runProperties}<w:t>Y</w:t></w:r></w:p>";
    }
}
