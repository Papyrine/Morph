using Morph.PDFium;
using SkiaSharp;

/// <summary>A page of shapes drawn by each of the painters, for reading its pixels.</summary>
static class ShapePainters
{
    /// <summary>A shape of a page, in points from the page's corner.</summary>
    public static FloatingShapeElement Shape(
        double x,
        double y,
        double width,
        double height,
        GradientFill? gradient = null,
        PatternFill? pattern = null,
        PresetShape preset = PresetShape.Rect,
        double rotation = 0) =>
        new()
        {
            WidthPoints = width,
            HeightPoints = height,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page,
            HorizontalPositionPoints = x,
            VerticalPositionPoints = y,
            Gradient = gradient,
            Pattern = pattern,
            Preset = preset,
            RotationDegrees = rotation
        };

    public static ParsedDocument Document(params FloatingShapeElement[] shapes) =>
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
                .. shapes,
                new ParagraphElement
                {
                    Runs = [],
                    Properties = new()
                }
            ]
        };

    /// <summary>The page as Skia, ImageSharp and a PDF's reader each draw it.</summary>
    public static IEnumerable<(string Painter, SKBitmap Page)> Draw(ParsedDocument document, int dpi)
    {
        var options = Options(dpi);
        byte[]? page = null;
        SkiaDocumentConverter.RenderPagesCounted(document, options, _ => page ??= Bytes(_));
        yield return ("Skia", SKBitmap.Decode(page));

        page = null;
        ImageSharpDocumentConverter.RenderPagesCounted(document, options, _ => page ??= Bytes(_));
        yield return ("ImageSharp", SKBitmap.Decode(page));

        var pdf = PdfRenderer.Render(document, new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        using var rasterized = PdfiumDocument.Load(pdf);
        yield return ("PDF", SKBitmap.Decode(rasterized.RenderPage(0, dpi)));
    }

    /// <summary>The page as <see cref="SvgPainter"/> writes it.</summary>
    public static string Svg(ParsedDocument document) =>
        SvgPage(document).Markup;

    /// <summary><see cref="Svg"/> with the pictures it shows.</summary>
    public static SvgPage SvgPage(ParsedDocument document)
    {
        var options = Options(96);
        var laidOut = ImageSharpDocumentConverter.Layout(document, options);
        using var context = ImageSharpDocumentConverter.CreateContext(document, options);
        return SvgPainter.PaintPage(laidOut.Pages[0], context, "Morph Text");
    }

    static ImageExportOptions Options(int dpi) =>
        new()
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory,
            DeterministicRendering = true
        };

    static byte[] Bytes(Action<Stream> write)
    {
        using var stream = new MemoryStream();
        write(stream);
        return stream.ToArray();
    }
}
