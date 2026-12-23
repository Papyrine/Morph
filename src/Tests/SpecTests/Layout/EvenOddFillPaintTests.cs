using Morph.PDFium;
using SkiaSharp;

/// <summary>
/// A shape filled by the even-odd rule (<see cref="FloatingShapeElement.EvenOdd"/>, a metafile's polygons)
/// keeps the hole of a ring whose two outlines run the same way round in every painter, where the
/// nonzero rule every other shape fills by covers it.
/// </summary>
public class EvenOddFillPaintTests
{
    // At 72 dpi a pixel is a point: a 100pt square at (100, 100) with a 50pt one inside it.
    const int dpi = 72;

    static ParsedDocument Document(bool evenOdd) =>
        new()
        {
            PageSettings = new()
            {
                WidthPoints = 300,
                HeightPoints = 300,
                MarginTop = 20,
                MarginBottom = 20,
                MarginLeft = 20,
                MarginRight = 20
            },
            Elements =
            [
                new FloatingShapeElement
                {
                    WidthPoints = 100,
                    HeightPoints = 100,
                    HorizontalAnchor = HorizontalAnchor.Page,
                    VerticalAnchor = VerticalAnchor.Page,
                    HorizontalPositionPoints = 100,
                    VerticalPositionPoints = 100,
                    FillColorHex = "000000",
                    Subpaths = [Square(0, 1), Square(0.25, 0.75)],
                    EvenOdd = evenOdd
                },
                new ParagraphElement
                {
                    Runs = [],
                    Properties = new()
                }
            ]
        };

    static IReadOnlyList<(double X, double Y)> Square(double near, double far) =>
        [(near, near), (far, near), (far, far), (near, far)];

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task The_bitmap_painters_fill_by_the_rule(bool evenOdd)
    {
        var options = new ImageExportOptions
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory,
            DeterministicRendering = true
        };
        var skia = new List<byte[]>();
        SkiaDocumentConverter.RenderPagesCounted(Document(evenOdd), options, _ => skia.Add(Page(_)));
        var imageSharp = new List<byte[]>();
        ImageSharpDocumentConverter.RenderPagesCounted(Document(evenOdd), options, _ => imageSharp.Add(Page(_)));

        await AssertRing(skia[0], evenOdd);
        await AssertRing(imageSharp[0], evenOdd);

        static byte[] Page(Action<Stream> write)
        {
            using var stream = new MemoryStream();
            write(stream);
            return stream.ToArray();
        }
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task The_pdf_painter_fills_by_the_rule(bool evenOdd)
    {
        var pdf = PdfRenderer.Render(Document(evenOdd), new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        using var rasterized = PdfiumDocument.Load(pdf);

        await AssertRing(rasterized.RenderPage(0, dpi), evenOdd);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task The_svg_painter_and_the_html_name_the_rule(bool evenOdd)
    {
        var options = new ImageExportOptions
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory
        };
        var document = Document(evenOdd);
        var laidOut = ImageSharpDocumentConverter.Layout(document, options);
        using var context = ImageSharpDocumentConverter.CreateContext(document, options);
        var page = SvgPainter.PaintPage(laidOut.Pages[0], context, "Morph Text").Markup;
        var html = HtmlExporter.Export(document);

        await Assert.That(page.Contains("fill-rule=\"evenodd\"")).IsEqualTo(evenOdd);
        await Assert.That(html.Contains("fill-rule=\"evenodd\"")).IsEqualTo(evenOdd);
    }

    // The band is inked, and the middle is unless the rule leaves it open.
    static async Task AssertRing(byte[] png, bool evenOdd)
    {
        using var bitmap = SKBitmap.Decode(png);

        await Assert.That(Inked(112, 150)).IsTrue();
        await Assert.That(Inked(150, 150)).IsEqualTo(!evenOdd);

        bool Inked(int x, int y)
        {
            var colour = bitmap.GetPixel(x, y);
            return colour.Alpha > 128 && colour.Red + colour.Green + colour.Blue < 384;
        }
    }
}
