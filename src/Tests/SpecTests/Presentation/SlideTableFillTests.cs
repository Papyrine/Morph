using SixLabors.ImageSharp;
using SixLabors.ImageSharp.PixelFormats;

/// <summary>
/// What fills a slide's table and its cells where it is more than a colour, drawn by every painter by the rules
/// read off PowerPoint 16's export (2026-12-24). A page of 72 dpi, so that a pixel is a point.
/// </summary>
public class SlideTableFillTests
{
    const string noGrid = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";
    const string lightStyle2Accent1 = "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}";
    const string themedStyle2Accent1 = "{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}";
    const string green = """<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>""";
    const string none = "<a:noFill/>";

    // Of three stops, whose blend is a plain one: black to white
    static string Line(int angle) =>
        $"""<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="50000"><a:srgbClr val="808080"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="{angle * 60000}"/></a:gradFill>""";

    // An empty one is no taller than the 20 points its row asks for
    static string Cell(string fill = "", string attributes = "", string text = "") =>
        $"""<a:tc {attributes}><a:txBody><a:bodyPr/><a:p>{(text.Length == 0 ? "" : $"<a:r><a:rPr/><a:t>{text}</a:t></a:r>")}<a:endParaRPr sz="800"/></a:p></a:txBody><a:tcPr>{fill}</a:tcPr></a:tc>""";

    // Columns of 100 and 60 and rows of 20 points, from the slide's corner
    static TestSlide Slide(string own, string styleId, params string[] rows) =>
        new(TestDeck.Table("""firstRow="1" """, styleId, [100, 60], rows).Replace("<a:tableStyleId>", $"{own}<a:tableStyleId>"));

    static ParsedDocument Document(TestSlide slide)
    {
        using var stream = TestDeck.Build(slide);
        return PowerPointConverter.Parse(stream, null);
    }

    static TableElement Table(ParsedDocument document) =>
        (TableElement) document.Elements.OfType<FloatingTextBoxElement>().Single().Content[0];

    // Each place in a gradient given as its share of the way from black to white
    static async Task Greys(ParsedDocument document, params (int X, int Y, double Share)[] expected) =>
        await Colors(document, [.. expected.Select(_ => (_.X, _.Y, new Rgba32((float) _.Share, (float) _.Share, (float) _.Share)))]);

    static async Task Colors(ParsedDocument document, params (int X, int Y, Rgba32 Color)[] expected)
    {
        foreach (var (painter, page) in ShapePainters.Draw(document, 72))
        {
            using (page)
            {
                foreach (var (x, y, color) in expected)
                {
                    var pixel = page.GetPixel(x, y);
                    var off = Math.Max(Math.Max(Math.Abs(pixel.Red - color.R), Math.Abs(pixel.Green - color.G)), Math.Abs(pixel.Blue - color.B));
                    await Assert.That(off).IsLessThan(9).Because($"{painter} has {pixel} at {x}, {y}");
                }
            }
        }
    }

    [Test]
    public async Task A_gradient_runs_over_its_cell_and_what_that_is_merged_over()
    {
        var document = Document(
            Slide(
                "",
                noGrid,
                Cell(Line(0)) + Cell(Line(0)),
                Cell(Line(0), "gridSpan=\"2\"") + Cell(green, "hMerge=\"1\""),
                Cell(Line(90), "rowSpan=\"2\"") + Cell(green),
                Cell(green, "vMerge=\"1\"") + Cell(Line(90))));

        await Greys(
            document,
            (25, 10, 0.25), (75, 10, 0.75), (115, 10, 0.25), (145, 10, 0.75),
            (40, 30, 0.25), (120, 30, 0.75),
            (50, 50, 0.25), (50, 70, 0.75), (130, 65, 0.25), (130, 75, 0.75));
    }

    [Test]
    public async Task A_cell_is_filled_as_tall_as_its_row_has_grown()
    {
        var document = Document(Slide("", noGrid, Cell(text: "One two three four five six seven eight nine ten") + Cell(Line(90)), Cell() + Cell()));

        var laidOut = ImageSharpDocumentConverter.Layout(document, new()
        {
            FontDirectory = ProjectFonts.Directory
        });
        var row = laidOut.Pages[0].Items.OfType<PlacedTableRow>().First();

        await Assert.That(row.Height).IsGreaterThan(40);
        await Assert.That(row.Fills.Single().Height).IsEqualTo(row.Height);
    }

    // Seen through a cell without a fill and one that says it has none, and not through a cell of its own colour
    [Test]
    public async Task The_tables_own_fill_runs_over_all_of_it()
    {
        var document = Document(Slide(Line(0), noGrid, Cell() + Cell(none), Cell(green) + Cell(Line(90)), Cell() + Cell()));

        await Greys(document, (40, 10, 0.25), (80, 10, 0.5), (120, 10, 0.75), (130, 25, 0.25), (130, 35, 0.75), (40, 50, 0.25), (120, 50, 0.75));
        await Colors(document, (40, 30, new(0, 255, 0)));
    }

    // Down as many rows as there are, at the heights they have come to
    [Test]
    public async Task The_tables_own_fill_runs_down_all_its_rows()
    {
        var document = Document(Slide(Line(90), noGrid, Cell() + Cell(), Cell() + Cell(), Cell() + Cell(), Cell() + Cell()));

        await Greys(document, (40, 20, 0.25), (40, 40, 0.5), (120, 60, 0.75));
    }

    // Themed Style 2's is the third of the theme's fills. The text box that holds the table is not filled with
    // it too, which would show through a table that has none
    [Test]
    [Arguments("", "4472C4")]
    [Arguments(green, "00FF00")]
    [Arguments(none, null)]
    public async Task The_tables_own_fill_is_in_place_of_its_styles(string own, string? expected)
    {
        var document = Document(Slide(own, themedStyle2Accent1, Cell() + Cell()));

        await Assert.That(Table(document).Properties.Fill?.FillColorHex).IsEqualTo(expected);
        await Assert.That(document.Elements.OfType<FloatingTextBoxElement>().Single().BackgroundColorHex).IsNull();
    }

    // In a cell taller than it, which sets it at its foot
    [Test]
    public async Task Fills_move_with_their_row()
    {
        var table = Table(Document(Slide(green, noGrid, Cell(Line(0)) + Cell())));
        var document = new ParsedDocument
        {
            PageSettings = new(),
            Elements =
            [
                new TableElement
                {
                    Rows =
                    [
                        new()
                        {
                            HeightPoints = 100,
                            Cells =
                            [
                                new()
                                {
                                    Content = [table],
                                    Properties = new()
                                    {
                                        VerticalAlignment = CellVerticalAlignment.Bottom
                                    }
                                }
                            ]
                        }
                    ]
                }
            ]
        };

        var outer = ImageSharpDocumentConverter.Layout(document, new()
        {
            FontDirectory = ProjectFonts.Directory
        }).Pages[0].Items.OfType<PlacedTableRow>().Single();
        var row = outer.Cells[0].Content.OfType<PlacedTableRow>().Single();

        await Assert.That(row.Y).IsGreaterThan(outer.Y + 50);
        await Assert.That(row.Fills.Count).IsEqualTo(2);
        await Assert.That(row.Fills.All(_ => _.Y == row.Y)).IsTrue();
    }

    // The first of the theme's fills, which Light Style 2 gives the cells of its first row: each has the whole
    // of the gradient
    [Test]
    public async Task A_styles_gradient_runs_over_each_cell()
    {
        var document = Document(
            Slide("", lightStyle2Accent1, Cell() + Cell(), Cell() + Cell()) with
            {
                Fills = Line(0) + TestDeck.PlaceholderFills
            });

        await Greys(document, (25, 10, 0.25), (75, 10, 0.75), (115, 10, 0.25), (145, 10, 0.75), (75, 30, 1));
    }

    // The left half red and the right half blue, 30 points wide
    static byte[] Halves() => Quarters(red, blue);

    static byte[] Quarters(Rgba32 lowerLeft, Rgba32 lowerRight)
    {
        using var image = new Image<Rgba32>(40, 40);
        image.ProcessPixelRows(rows =>
        {
            for (var y = 0; y < rows.Height; y++)
            {
                rows.GetRowSpan(y)[..20].Fill(y < 20 ? red : lowerLeft);
                rows.GetRowSpan(y)[20..].Fill(y < 20 ? blue : lowerRight);
            }
        });
        using var stream = new MemoryStream();
        image.SaveAsPng(stream);
        return stream.ToArray();
    }

    static string Picture(string placed) =>
        $"""<a:blipFill><a:blip r:embed="rIdPicture"/>{placed}</a:blipFill>""";

    static string Tiled(string alignment) =>
        Picture($"""<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="{alignment}"/>""");

    static readonly Rgba32 red = new(255, 0, 0);
    static readonly Rgba32 blue = new(0, 0, 255);

    [Test]
    public async Task A_picture_is_stretched_over_its_cell()
    {
        const string stretched = "<a:stretch><a:fillRect/></a:stretch>";
        var document = Document(
            Slide("", noGrid, Cell(Picture(stretched)) + Cell(Picture($"""<a:srcRect l="50000"/>{stretched}""")), Cell() + Cell()) with
            {
                Picture = Halves()
            });

        await Colors(document, (40, 10, red), (60, 10, blue), (110, 10, blue), (150, 10, blue), (40, 30, new(255, 255, 255)));
    }

    // From the table's corner, so that they run on from one cell to the next: the second cell is 100 across,
    // ten into the fourth tile. Those aligned to the middle are where a box of the cell's own size has them, but
    // still from the table's corner: 15 across in one 60 wide
    [Test]
    [Arguments("tl", 103, 110, 123)]
    [Arguments("ctr", 110, 125, 140)]
    public async Task A_pictures_tiles_are_laid_from_the_tables_corner(string alignment, int redAt, int blueAt, int redAgainAt)
    {
        var document = Document(
            Slide("", noGrid, Cell(green) + Cell(Tiled(alignment)), Cell() + Cell()) with
            {
                Picture = Halves()
            });

        await Colors(document, (redAt, 10, red), (blueAt, 10, blue), (redAgainAt, 10, red));
    }

    // And down it: the second row is 20 down, a third into the first tile's lower half
    [Test]
    public async Task A_pictures_tiles_run_on_from_row_to_row()
    {
        var lowerLeft = new Rgba32(0, 255, 0);
        var lowerRight = new Rgba32(255, 255, 0);
        var document = Document(
            Slide("", noGrid, Cell() + Cell(), Cell(Tiled("tl")) + Cell()) with
            {
                Picture = Quarters(lowerLeft, lowerRight)
            });

        await Colors(document, (7, 25, lowerLeft), (22, 25, lowerRight), (7, 35, red), (22, 35, blue));
    }

    [Test]
    public async Task The_svg_and_the_html_fill_the_cells()
    {
        var document = Document(
            Slide(green, noGrid, Cell(Line(0)) + Cell(Picture("<a:stretch/>")), Cell("""<a:pattFill prst="lgGrid"/>""") + Cell()) with
            {
                Picture = Halves()
            });

        foreach (var markup in (string[]) [ShapePainters.Svg(document), HtmlExporter.Export(document)])
        {
            await Assert.That(markup).Contains("<linearGradient ");
            await Assert.That(markup).Contains("<image ");
            await Assert.That(markup).Contains("<pattern ");
        }
    }

    // Each cell's in an <svg> as large as the cell comes out, and the table's behind them all
    [Test]
    public async Task The_html_lays_a_fill_under_its_cell()
    {
        var html = HtmlExporter.Export(Document(Slide(green, noGrid, Cell(Line(0)) + Cell(), Cell() + Cell())));

        const string svg = """<svg style="position: absolute; left: 0; top: 0; width: 100%; height: 100%; z-index: -1" viewBox="0 0 """;
        await Assert.That(html).Contains($"""<div style="position: relative; width: fit-content">{svg}160 40""");
        await Assert.That(html.Split(svg).Length - 1).IsEqualTo(2);
        await Assert.That(html).Matches("<t[dh][^>]*position: relative[^>]*><svg [^>]*viewBox=\"0 0 100 20\"");
    }
}
