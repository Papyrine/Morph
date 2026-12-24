/// <summary>
/// A pattern fill drawn by every painter as PowerPoint 16 draws it (2026-12-24): eight by eight pixels of
/// 0.75pt, laid from the page's corner whatever the shape's own, and neither turned nor flipped with it.
/// </summary>
public class PatternFillPaintTests
{
    static readonly PatternFill grid = new()
    {
        Preset = "lgGrid",
        ForeColorHex = "FF0000",
        BackColorHex = "0000FF"
    };

    // lgGrid is its cell's first row and first column. At 96 dpi a pattern pixel is a pixel of the page.
    static bool IsLine(int x, int y) =>
        x % 8 == 0 || y % 8 == 0;

    [Test]
    public async Task The_cells_are_the_pages_and_not_the_shapes()
    {
        // At pixels 53 and 67, which no cell starts at, and a second shape at others again
        var document = ShapePainters.Document(
            ShapePainters.Shape(39.75, 50.25, 60, 60, pattern: grid),
            ShapePainters.Shape(150.75, 60.75, 60, 60, pattern: grid));

        foreach (var (painter, page) in ShapePainters.Draw(document, 96))
        {
            using (page)
            {
                var wrong = 0;
                foreach (var (left, top) in ((int, int)[]) [(53, 67), (201, 81)])
                {
                    for (var y = top; y < top + 80; y++)
                    {
                        for (var x = left; x < left + 80; x++)
                        {
                            var color = page.GetPixel(x, y);
                            var expected = IsLine(x, y) ? (color.Red > 200 && color.Blue < 60) : (color.Blue > 200 && color.Red < 60);
                            wrong += expected ? 0 : 1;
                        }
                    }
                }

                await Assert.That(wrong).IsEqualTo(0).Because(painter);
            }
        }
    }

    [Test]
    public async Task A_turned_shape_leaves_its_pattern_level()
    {
        var document = ShapePainters.Document(ShapePainters.Shape(60, 60, 120, 120, pattern: grid, rotation: 30));

        foreach (var (painter, page) in ShapePainters.Draw(document, 96))
        {
            using (page)
            {
                var wrong = 0;
                for (var y = 130; y < 190; y++)
                {
                    for (var x = 130; x < 190; x++)
                    {
                        wrong += page.GetPixel(x, y).Red > 200 == IsLine(x, y) ? 0 : 1;
                    }
                }

                await Assert.That(wrong).IsEqualTo(0).Because(painter);

                // Its outline turned: the box's own corner is outside it
                await Assert.That(page.GetPixel(83, 83).Blue - page.GetPixel(83, 83).Red).IsBetween(-5, 5).Because(painter);
            }
        }
    }

    // Each colour is over what is behind the shape, and the background's is not under the pattern's own
    // pixels: PowerPoint draws half-clear red as FF7F7F and quarter-clear blue as BFBFFF over white.
    [Test]
    public async Task Each_colour_has_its_own_opacity()
    {
        var clear = grid with
        {
            ForeAlpha = 0.5,
            BackAlpha = 0.25
        };
        var document = ShapePainters.Document(ShapePainters.Shape(60, 60, 60, 60, pattern: clear));

        foreach (var (painter, page) in ShapePainters.Draw(document, 96))
        {
            using (page)
            {
                var line = page.GetPixel(96, 100);
                var between = page.GetPixel(100, 100);

                await Assert.That((int) line.Red).IsBetween(254, 255).Because(painter);
                await Assert.That((int) line.Blue).IsBetween(125, 129).Because(painter);
                await Assert.That((int) between.Red).IsBetween(189, 193).Because(painter);
                await Assert.That((int) between.Blue).IsBetween(254, 255).Because(painter);
            }
        }
    }

    [Test]
    public async Task The_svg_repeats_a_cell_from_the_pages_corner()
    {
        var page = ShapePainters.Svg(ShapePainters.Document(ShapePainters.Shape(39.75, 50.25, 60, 60, pattern: grid)));

        await Assert.That(page).Contains("<pattern ");
        await Assert.That(page).Contains("patternUnits=\"userSpaceOnUse\"");
        await Assert.That(page).Contains("width=\"6\" height=\"6\"");
    }

    [Test]
    public async Task The_html_repeats_a_cell()
    {
        var html = HtmlExporter.Export(ShapePainters.Document(ShapePainters.Shape(39.75, 50.25, 60, 60, pattern: grid)));

        await Assert.That(html).Contains("<pattern ");
        await Assert.That(html).Contains("patternUnits=\"userSpaceOnUse\"");
    }
}
