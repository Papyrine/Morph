using Morph.PDFium;
using SkiaSharp;
using TUnit.Assertions.Enums;

/// <summary>
/// Where a dashed box border's pattern runs. Word's XPS (<c>_probe_dashes</c>, 2026-12-16: dotted,
/// dashed, dashSmallGap, dotDash and dotDotDash as paragraph boxes at sz 8 and 48) draws each corner
/// as a solid square a width on a side and strokes each edge between the inner corners, the pattern
/// starting at the left or top one. Morph had started it at the outer corner, and drawn
/// <c>dashed</c> with a gap of two widths where Word's is one, so a 3pt dashed box in
/// border_style_variants had 13px gaps against Word's 6.
/// </summary>
public class DashedBorderTests
{
    // At 72 dpi a pixel is a point.
    const int dpi = 72;

    [Test]
    public async Task A_horizontal_draws_its_corners_solid_and_dashes_between_them()
    {
        var spans = BorderStroke.DashSpans(BorderLineStyle.Dashed, 100, 400, 6, horizontal: true, cornerAtStart: true, cornerAtEnd: true);

        await Assert.That(spans).IsEquivalentTo(
            [
                new BorderStroke.DashSpan(100, 106, true),
                new BorderStroke.DashSpan(394, 400, true),
                new BorderStroke.DashSpan(106, 394, false)
            ],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_vertical_runs_between_the_corners_the_horizontals_drew()
    {
        var spans = BorderStroke.DashSpans(BorderLineStyle.Dotted, 100, 400, 6, horizontal: false, cornerAtStart: true, cornerAtEnd: true);

        await Assert.That(spans).IsEquivalentTo([new BorderStroke.DashSpan(106, 394, false)], CollectionOrdering.Matching);
    }

    [Test]
    public async Task An_edge_with_no_neighbour_dashes_from_its_end()
    {
        var spans = BorderStroke.DashSpans(BorderLineStyle.Dashed, 100, 400, 6, horizontal: true, cornerAtStart: false, cornerAtEnd: false);

        await Assert.That(spans).IsEquivalentTo([new BorderStroke.DashSpan(100, 400, false)], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_small_gap_tile_opens_with_half_a_dash()
    {
        // Word's 1pt tile is ##.## of 0.6pt pixels: the first dash after the corner is two widths,
        // then the gap, then the pattern's four-width dashes.
        var spans = BorderStroke.DashSpans(BorderLineStyle.DashSmallGap, 100, 400, 6, horizontal: false, cornerAtStart: true, cornerAtEnd: true);

        await Assert.That(spans).IsEquivalentTo(
            [
                new BorderStroke.DashSpan(106, 118, true),
                new BorderStroke.DashSpan(124, 394, false)
            ],
            CollectionOrdering.Matching);
    }

    // A 6pt dashed box: along the top band, the corner and the first dash run together (6 + 18),
    // then a gap of one width and the next dash. Down the left band the same, because the corner
    // the top drew meets the vertical's first dash.
    [Test]
    public async Task Every_painter_starts_the_pattern_at_the_inner_corner()
    {
        var document = Document();

        await AssertPattern(Raster(document, skia: true));
        await AssertPattern(Raster(document, skia: false));

        var pdf = PdfRenderer.Render(document, new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        using var rasterized = PdfiumDocument.Load(pdf);
        await AssertPattern(rasterized.RenderPage(0, dpi));

        // The SVG painter writes the corner as a rect and the edge as a dashed line from the inner
        // corner.
        var options = new ImageExportOptions
        {
            Dpi = dpi,
            FontDirectory = ProjectFonts.Directory
        };
        var laidOut = ImageSharpDocumentConverter.Layout(document, options);
        using var context = ImageSharpDocumentConverter.CreateContext(document, options);
        var markup = SvgPainter.PaintPage(laidOut.Pages[0], context, "Morph Text").Markup;
        var lines = Regex.Matches(markup, "<line x1=\"([^\"]*)\" y1=\"([^\"]*)\" x2=\"([^\"]*)\" y2=\"([^\"]*)\"[^>]*stroke-dasharray=\"18 6\"");
        await Assert.That(lines.Count).IsEqualTo(4);
        var corners = Regex.Matches(markup, "<rect [^>]*width=\"6\" height=\"6\"");
        await Assert.That(corners.Count).IsEqualTo(4);
    }

    static async Task AssertPattern(byte[] png)
    {
        using var bitmap = SKBitmap.Decode(png);
        var top = FirstDark(bitmap.Height, _ => Row(bitmap, _));
        var left = FirstDark(bitmap.Width, _ => Column(bitmap, _));

        // The middle of each band.
        var across = Runs(bitmap.Width, _ => Dark(bitmap.GetPixel(_, top + 3)));
        var down = Runs(bitmap.Height, _ => Dark(bitmap.GetPixel(left + 3, _)));

        foreach (var runs in new[] {across, down})
        {
            await Assert.That(runs.Count).IsGreaterThan(3);
            await Assert.That(runs[0].End - runs[0].Start).IsEqualTo(24).Within(1);
            await Assert.That(runs[1].Start - runs[0].End).IsEqualTo(6).Within(1);
            await Assert.That(runs[1].End - runs[1].Start).IsEqualTo(18).Within(1);
        }
    }

    static bool Row(SKBitmap bitmap, int y)
    {
        for (var x = 0; x < bitmap.Width; x++)
        {
            if (Dark(bitmap.GetPixel(x, y)))
            {
                return true;
            }
        }

        return false;
    }

    static bool Column(SKBitmap bitmap, int x)
    {
        for (var y = 0; y < bitmap.Height; y++)
        {
            if (Dark(bitmap.GetPixel(x, y)))
            {
                return true;
            }
        }

        return false;
    }

    static int FirstDark(int count, Func<int, bool> dark)
    {
        for (var i = 0; i < count; i++)
        {
            if (dark(i))
            {
                return i;
            }
        }

        return -1;
    }

    static List<(int Start, int End)> Runs(int count, Func<int, bool> dark)
    {
        var runs = new List<(int Start, int End)>();
        int? start = null;
        for (var i = 0; i <= count; i++)
        {
            var isDark = i < count && dark(i);
            if (isDark && start == null)
            {
                start = i;
            }
            else if (!isDark && start is { } begun)
            {
                runs.Add((begun, i));
                start = null;
            }
        }

        return runs;
    }

    static bool Dark(SKColor colour) =>
        colour.Alpha >= 128 && colour.Red + colour.Green + colour.Blue <= 384;

    // One paragraph boxed by a 6pt dashed border, its text no more than a space so nothing but
    // the border is dark, set large enough that the verticals run three dashes and more.
    static ParsedDocument Document()
    {
        var edge = new BorderEdge
        {
            IsVisible = true,
            WidthPoints = 6,
            ColorHex = "000000",
            Style = BorderLineStyle.Dashed
        };

        return new()
        {
            PageSettings = new()
            {
                WidthPoints = 400,
                HeightPoints = 300,
                MarginTop = 40,
                MarginBottom = 40,
                MarginLeft = 40,
                MarginRight = 40
            },
            Elements =
            [
                new ParagraphElement
                {
                    Runs =
                    [
                        new()
                        {
                            Text = " ",
                            Properties = new()
                            {
                                FontFamily = "Aptos",
                                FontSizePoints = 72
                            }
                        }
                    ],
                    Properties = new()
                    {
                        Borders = new()
                        {
                            Top = edge,
                            Bottom = edge,
                            Left = edge,
                            Right = edge
                        }
                    }
                }
            ]
        };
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
}
