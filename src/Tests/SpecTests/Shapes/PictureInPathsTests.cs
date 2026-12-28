/// <summary>
/// A picture shows in a shape's paths as a colour does, whether it fills the shape or is cut to it: Word 16 fills
/// each path by itself, by the even-odd rule, as much lighter or darker as the path says, and wherever it runs, past
/// the shape's box as well (its XPS, 2026-12-28). So a picture of one colour comes out as that colour would, in each
/// painter.
/// </summary>
public class PictureInPathsTests
{
    const string hex = "C86432";

    static readonly byte[] picture = PicturePainters.Png(100, 60, (_, _) => new(200, 100, 50));

    static readonly string left = ShapeFiles.Contour(true, (0, 0), (5, 0), (5, 6), (0, 6));
    static readonly string right = ShapeFiles.Contour(true, (5, 0), (10, 0), (10, 6), (5, 6));

    // The paths' boxes are 10 by 6, as the shape is 100 by 60pt
    static string Path(string content, string attributes = "") =>
        $"""<a:path w="10" h="6" {attributes}>{content}</a:path>""";

    static readonly Dictionary<string, string> geometries = new()
    {
        ["shaded"] = ShapeFiles.Geometry(Path(left, """fill="lighten" """) + Path(right, """fill="darken" """)),
        ["shaded less"] = ShapeFiles.Geometry(Path(left, """fill="lightenLess" """) + Path(right, """fill="darkenLess" """)),
        ["unfilled"] = ShapeFiles.Geometry(Path(left) + Path(right, """fill="none" """)),
        ["crossing"] = ShapeFiles.Geometry(Path(ShapeFiles.Contour(true, (0, 0), (8, 0), (8, 4), (2, 4), (2, 2), (10, 2), (10, 6), (0, 6)))),
        ["one over another"] = ShapeFiles.Geometry(Path(left + ShapeFiles.Contour(true, (2, 2), (8, 2), (8, 4), (2, 4)))),
        ["past the box"] = """<a:prstGeom prst="wedgeRectCallout"><a:avLst><a:gd name="adj1" fmla="val 70000"/><a:gd name="adj2" fmla="val 100000"/></a:avLst></a:prstGeom>""",
        ["preset"] = """<a:prstGeom prst="can"><a:avLst/></a:prstGeom>"""
    };

    public static IEnumerable<(string Geometry, string Turn)> Cases() =>
    [
        .. geometries.Keys.Select(_ => (_, "")),
        ("past the box", """rot="1800000" flipH="1" """),
        ("shaded", """rot="5400000" """)
    ];

    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task APictureThatFillsAShape_ShowsAsAColorWould(string geometry, string turn) =>
        await AreAlike(
            Shape(geometry, turn, """<a:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"""),
            Shape(geometry, turn, ShapeFiles.Solid(hex)));

    [Test]
    [MethodDataSource(nameof(Cases))]
    public async Task APictureCutToAnOutline_ShowsAsAColorWould(string geometry, string turn) =>
        await AreAlike(
            Drawing(
                "http://schemas.openxmlformats.org/drawingml/2006/picture",
                $"""
                 <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>
                 <pic:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{Frame(turn)}{geometries[geometry]}</pic:spPr></pic:pic>
                 """),
            Shape(geometry, turn, ShapeFiles.Solid(hex)));

    static ParsedDocument Shape(string geometry, string turn, string fill) =>
        Drawing(
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
            $"<wps:wsp><wps:cNvSpPr/><wps:spPr>{Frame(turn)}{geometries[geometry]}{fill}</wps:spPr><wps:bodyPr/></wps:wsp>");

    static string Frame(string turn) =>
        $"""<a:xfrm {turn}><a:off x="0" y="0"/><a:ext cx="1270000" cy="762000"/></a:xfrm>""";

    // 100pt down and across a page of 300, so that what runs past the box is on it
    static ParsedDocument Drawing(string uri, string drawing) =>
        PictureFiles.Document(
            picture,
            $"""
             <w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
             <wp:positionH relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>
             <wp:extent cx="1270000" cy="762000"/><wp:wrapNone/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="{uri}">{drawing}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>
             """);

    // But for the pixels of their edges, which are clipped in one and filled in the other
    static async Task AreAlike(ParsedDocument document, ParsedDocument expected)
    {
        foreach (var ((painter, page), (_, wanted)) in PicturePainters.Draw(document).Zip(PicturePainters.Draw(expected)))
        {
            var apart = new List<string>();
            var drawn = 0;
            for (var y = 0; y < page.Height; y++)
            {
                for (var x = 0; x < page.Width; x++)
                {
                    drawn += wanted[x, y] == new Rgba32(255, 255, 255) ? 0 : 1;
                    if (Apart(page[x, y], wanted[x, y]) > 12 &&
                        !IsEdge(wanted, x, y))
                    {
                        apart.Add($"{x} {y}: {page[x, y]}, not {wanted[x, y]}");
                    }
                }
            }

            await Assert.That(drawn).IsGreaterThan(1000);
            await Assert.That(apart).IsEmpty().Because(painter);
        }
    }

    static bool IsEdge(Image<Rgba32> page, int x, int y)
    {
        for (var down = Math.Max(0, y - 1); down <= Math.Min(page.Height - 1, y + 1); down++)
        {
            for (var across = Math.Max(0, x - 1); across <= Math.Min(page.Width - 1, x + 1); across++)
            {
                if (Apart(page[across, down], page[x, y]) > 12)
                {
                    return true;
                }
            }
        }

        return false;
    }

    static int Apart(Rgba32 one, Rgba32 other) =>
        Math.Max(Math.Abs(one.R - other.R), Math.Max(Math.Abs(one.G - other.G), Math.Abs(one.B - other.B)));
}
