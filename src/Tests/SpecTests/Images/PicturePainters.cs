using Morph.PDFium;
using SkiaSharp;
using Svg.Skia;

/// <summary>
/// A page of pictures drawn by each of the painters and written by the HTML export, for reading its pixels.
/// </summary>
static class PicturePainters
{
    // The page's side, in points.
    const int page = 300;

    /// <summary>Makes a PNG out of the colour at each of its pixels.</summary>
    public static byte[] Png(int width, int height, Func<int, int, Rgba32> color)
    {
        using var image = new Image<Rgba32>(width, height);
        for (var y = 0; y < height; y++)
        {
            for (var x = 0; x < width; x++)
            {
                image[x, y] = color(x, y);
            }
        }

        using var stream = new MemoryStream();
        image.SaveAsPng(stream);
        return stream.ToArray();
    }

    /// <summary>A 300 by 300pt page, white, of these elements.</summary>
    public static ParsedDocument Document(params DocumentElement[] elements) =>
        new()
        {
            PageSettings = new()
            {
                WidthPoints = page,
                HeightPoints = page,
                MarginTop = 20,
                MarginBottom = 20,
                MarginLeft = 20,
                MarginRight = 20
            },
            Elements =
            [
                .. elements,
                new ParagraphElement
                {
                    Runs = [],
                    Properties = new()
                }
            ]
        };

    /// <summary>
    /// The page as Skia and ImageSharp paint it, as a PDF's reader draws it and as a browser would the page
    /// that <see cref="SvgPainter"/> writes.
    /// </summary>
    public static IEnumerable<(string Painter, Image<Rgba32> Page)> Draw(ParsedDocument document, int dpi = 72)
    {
        var options = Options(dpi);
        byte[]? drawn = null;
        SkiaDocumentConverter.RenderPagesCounted(document, options, _ => drawn ??= Bytes(_));
        yield return ("Skia", Image.Load<Rgba32>(drawn!));

        drawn = null;
        ImageSharpDocumentConverter.RenderPagesCounted(document, options, _ => drawn ??= Bytes(_));
        yield return ("ImageSharp", Image.Load<Rgba32>(drawn!));

        var pdf = PdfRenderer.Render(document, new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        using var rasterized = PdfiumDocument.Load(pdf);
        yield return ("PDF", Image.Load<Rgba32>(rasterized.RenderPage(0, dpi)));

        yield return ("SVG", Image.Load<Rgba32>(Rasterized(Svg(document, dpi), dpi)));
    }

    /// <summary>The page as <see cref="SvgPainter"/> writes it, its pictures beside it.</summary>
    public static SvgPage Svg(ParsedDocument document, int dpi = 72)
    {
        var options = Options(dpi);
        var laidOut = ImageSharpDocumentConverter.Layout(document, options);
        using var context = ImageSharpDocumentConverter.CreateContext(document, options);
        return SvgPainter.PaintPage(laidOut.Pages[0], context, "Morph Text");
    }

    /// <summary>The PNG pictures of the document's HTML, in order, as a browser is given them.</summary>
    public static List<Image<Rgba32>> Html(ParsedDocument document) =>
        Regex
            .Matches(HtmlExporter.Export(document, new() {EmitDocument = false}), "data:image/png;base64,([^\"]*)")
            .Select(_ => Image.Load<Rgba32>(Convert.FromBase64String(_.Groups[1].Value)))
            .ToList();

    static byte[] Rasterized(SvgPage written, int dpi)
    {
        // The script hands the browser each picture by its number.
        var markup = Regex.Replace(written.Markup, "data-i=\"(\\d+)\"", _ => $"href=\"data:image/png;base64,{Convert.ToBase64String(written.Images[int.Parse(_.Groups[1].Value, CultureInfo.InvariantCulture)])}\"");
        using var svg = SKSvg.CreateFromSvg(markup);
        using var bitmap = new SKBitmap(page * dpi / 72, page * dpi / 72);
        using var canvas = new SKCanvas(bitmap);
        canvas.Clear(SKColors.White);
        canvas.Scale(bitmap.Width / svg.Picture!.CullRect.Width, bitmap.Height / svg.Picture.CullRect.Height);
        canvas.DrawPicture(svg.Picture);
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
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
