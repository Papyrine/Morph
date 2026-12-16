using Morph.PDFium;
using SkiaSharp;

/// <summary>
/// Where a picture's <c>a:ln</c> lies against its edge. Without a bevel Word strokes it as a band
/// outside the picture, whatever <c>algn</c> says (<c>_probe_picln2</c>). A picture with an
/// <c>a:sp3d/a:bevelT</c> goes through Word's 3-D path, which honours <c>algn</c>: in
/// <c>_probe_picln4</c> (2026-12-16) a 12pt centred line framed a 150×100pt picture at 162pt across
/// around a 138pt opening, an inside one at 150 around 126, and the picture under it kept its size.
/// newsletters/01's page-4 photos are bevelled under 7pt centred white lines; Morph had drawn their
/// frames 3.5pt too far out on every side.
/// </summary>
public class PictureOutlinePlacementTests
{
    const int emu = 12700;

    // A 120 x 60pt white picture at (100, 100) under a 10pt black line. At 72 dpi a pixel is a point.
    const int dpi = 72;

    static readonly PageSettings page = new()
    {
        WidthPoints = 300,
        HeightPoints = 300,
        MarginTop = 20,
        MarginBottom = 20,
        MarginLeft = 20,
        MarginRight = 20
    };

    static readonly byte[] whitePng = WhitePng();

    static byte[] WhitePng()
    {
        using var bitmap = new SKBitmap(8, 4);
        bitmap.Erase(SKColors.White);
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    [Test]
    public async Task A_bevel_makes_the_line_follow_its_alignment()
    {
        var outlines = ParsedOutlines(
            ("ctr", ""),
            ("ctr", "<a:sp3d><a:contourClr><a:srgbClr val=\"FFFFFF\"/></a:contourClr></a:sp3d>"),
            ("ctr", "<a:sp3d><a:bevelT w=\"25400\" h=\"19050\"/></a:sp3d>"),
            ("in", "<a:sp3d><a:bevelT w=\"25400\" h=\"19050\"/></a:sp3d>"),
            ("in", ""));

        // No 3-D, or a contour alone: outside, as _probe_picln2 drew ctr and in alike.
        await Assert.That(outlines[0].Placement).IsEqualTo(ImageOutlinePlacement.Outside);
        await Assert.That(outlines[1].Placement).IsEqualTo(ImageOutlinePlacement.Outside);
        await Assert.That(outlines[4].Placement).IsEqualTo(ImageOutlinePlacement.Outside);

        // A bevel: the line where algn puts it.
        await Assert.That(outlines[2].Placement).IsEqualTo(ImageOutlinePlacement.Centred);
        await Assert.That(outlines[3].Placement).IsEqualTo(ImageOutlinePlacement.Inside);

        await Assert.That(outlines[0].PathOffset).IsEqualTo(6);
        await Assert.That(outlines[2].PathOffset).IsEqualTo(0);
        await Assert.That(outlines[3].PathOffset).IsEqualTo(-6);
    }

    [Test]
    [Arguments("Outside", 90, 100, 220, 230)]
    [Arguments("Centred", 95, 105, 215, 225)]
    [Arguments("Inside", 100, 110, 210, 220)]
    public async Task Every_painter_strokes_the_band_where_the_placement_puts_it(string placement, int outerLeft, int innerLeft, int innerRight, int outerRight)
    {
        var document = Document(Enum.Parse<ImageOutlinePlacement>(placement));

        await AssertBand(Raster(document, skia: true), outerLeft, innerLeft, innerRight, outerRight);
        await AssertBand(Raster(document, skia: false), outerLeft, innerLeft, innerRight, outerRight);

        var pdf = PdfRenderer.Render(document, new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        using var rasterized = PdfiumDocument.Load(pdf);
        await AssertBand(rasterized.RenderPage(0, dpi), outerLeft, innerLeft, innerRight, outerRight);

        // The SVG painter writes the stroke's path: centred on the band.
        var options = new ImageExportOptions
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory
        };
        var laidOut = ImageSharpDocumentConverter.Layout(document, options);
        using var context = ImageSharpDocumentConverter.CreateContext(document, options);
        var markup = SvgPainter.PaintPage(laidOut.Pages[0], context, "Morph Text").Markup;
        var rectangle = Regex.Match(markup, "<rect x=\"([^\"]*)\" y=\"[^\"]*\" width=\"([^\"]*)\"[^>]*fill=\"none\"");
        await Assert.That(rectangle.Success).IsTrue();
        var x = double.Parse(rectangle.Groups[1].Value, CultureInfo.InvariantCulture);
        var width = double.Parse(rectangle.Groups[2].Value, CultureInfo.InvariantCulture);
        await Assert.That(x).IsEqualTo((outerLeft + innerLeft) / 2.0).Within(0.01);
        await Assert.That(x + width).IsEqualTo((innerRight + outerRight) / 2.0).Within(0.01);
    }

    static ParsedDocument Document(ImageOutlinePlacement placement) =>
        new()
        {
            PageSettings = page,
            Elements =
            [
                new FloatingImageElement
                {
                    ImageData = whitePng,
                    ContentType = "image/png",
                    WidthPoints = 120,
                    HeightPoints = 60,
                    HorizontalAnchor = HorizontalAnchor.Page,
                    VerticalAnchor = VerticalAnchor.Page,
                    HorizontalPositionPoints = 100,
                    VerticalPositionPoints = 100,
                    Outline = new(10, "000000", 1, placement)
                },
                new ParagraphElement
                {
                    Runs = [],
                    Properties = new()
                }
            ]
        };

    // The dark runs across the picture's middle row: the band's left and right sides.
    static async Task AssertBand(byte[] png, int outerLeft, int innerLeft, int innerRight, int outerRight)
    {
        using var bitmap = SKBitmap.Decode(png);
        var runs = new List<(int Start, int End)>();
        int? start = null;
        for (var x = 0; x < bitmap.Width; x++)
        {
            var colour = bitmap.GetPixel(x, 130);
            var dark = colour.Alpha >= 128 && colour.Red + colour.Green + colour.Blue <= 384;
            if (dark && start == null)
            {
                start = x;
            }
            else if (!dark && start is { } begun)
            {
                runs.Add((begun, x));
                start = null;
            }
        }

        await Assert.That(runs.Count).IsEqualTo(2);
        await Assert.That(runs[0].Start).IsEqualTo(outerLeft).Within(1);
        await Assert.That(runs[0].End).IsEqualTo(innerLeft).Within(1);
        await Assert.That(runs[1].Start).IsEqualTo(innerRight).Within(1);
        await Assert.That(runs[1].End).IsEqualTo(outerRight).Within(1);
    }

    static byte[] Raster(ParsedDocument document, bool skia)
    {
        var options = new ImageExportOptions
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory,
            DeterministicRendering = true
        };
        byte[]? result = null;

        void Sink(Action<Stream> writePng)
        {
            using var stream = new MemoryStream();
            writePng(stream);
            result ??= stream.ToArray();
        }

        if (skia)
        {
            SkiaDocumentConverter.RenderPagesCounted(document, options, Sink);
        }
        else
        {
            ImageSharpDocumentConverter.RenderPagesCounted(document, options, Sink);
        }

        return result!;
    }

    // One inline picture per paragraph under a 12pt red line, each with its algn and 3-D markup.
    static List<ImageOutline> ParsedOutlines(params (string Align, string ThreeD)[] pictures)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var imagePart = main.AddImagePart(ImagePartType.Png);
            using (var target = imagePart.GetStream(FileMode.Create))
            {
                target.Write(whitePng);
            }

            var imageId = main.GetIdOfPart(imagePart);
            var body = string.Concat(pictures.Select((_, index) => Paragraph(_.Align, _.ThreeD, imageId, index + 1)));
            main.Document = new(
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
                "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                $"<w:body>{body}<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }

        stream.Position = 0;
        var parsed = new DocumentParser().Parse(stream);
        return parsed.Elements
            .OfType<ParagraphElement>()
            .SelectMany(_ => _.Runs)
            .Select(_ => _.InlineImageOutline)
            .OfType<ImageOutline>()
            .ToList();
    }

    static string Paragraph(string align, string threeD, string imageId, int identifier) =>
        "<w:p><w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">" +
        $"<wp:extent cx=\"{150 * emu}\" cy=\"{100 * emu}\"/><wp:docPr id=\"{identifier}\" name=\"Picture {identifier}\"/>" +
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
        $"<pic:nvPicPr><pic:cNvPr id=\"{identifier}\" name=\"Picture {identifier}\"/><pic:cNvPicPr/></pic:nvPicPr>" +
        $"<pic:blipFill><a:blip r:embed=\"{imageId}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
        $"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{150 * emu}\" cy=\"{100 * emu}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" +
        $"<a:ln w=\"{12 * emu}\" cap=\"sq\" algn=\"{align}\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:miter lim=\"800000\"/></a:ln>" +
        (threeD.Length > 0 ? "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"twoPt\" dir=\"t\"/></a:scene3d>" + threeD : "") +
        "</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";
}
