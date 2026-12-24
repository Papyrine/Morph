using SixLabors.ImageSharp;
using SixLabors.ImageSharp.PixelFormats;
using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// A picture cut to an outline and a shape filled with one, each 200 by 100pt in the page's corner: what the
/// picture runs over, read off PowerPoint 16, Word 16 and Excel 16, which agree (2026-12-24).
/// </summary>
public class PictureFilledShapeTests
{
    const string wordShape = "Word shape";
    const string wordPicture = "Word picture";
    const string shapeInHeader = "Word shape in a header";
    const string shapeBehindInHeader = "Word shape behind the text of a header";
    const string shapeBehind = "Word shape behind the text";
    const string groupedBehind = "Word shape in a group behind the text";
    const string grouped = "Word shape in a group";
    const string slideShape = "slide shape";
    const string slidePicture = "slide picture";

    const string drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string stretched = "<a:stretch><a:fillRect/></a:stretch>";

    static readonly Rgba32 red = new(255, 0, 0);
    static readonly Rgba32 blue = new(0, 0, 255);
    static readonly Rgba32 green = new(0, 255, 0);
    static readonly Rgba32 yellow = new(255, 255, 0);
    static readonly Rgba32 white = new(255, 255, 255);

    // A square filled with nothing in one corner and a filled one in the other
    static string Aside(int from, int to) =>
        ShapeFiles.Geometry(
            $"""<a:path w="100" h="100" fill="none">{Square(100 - to, 100 - from)}</a:path><a:path w="100" h="100">{Square(from, to)}</a:path>""");

    static string Square(int from, int to) =>
        ShapeFiles.Contour(true, (from, from), (to, from), (to, to), (from, to));

    // Red and blue over green and yellow, 40 pixels square and so 30 points
    static byte[] Quarters()
    {
        using var image = new Image<Rgba32>(40, 40);
        image.ProcessPixelRows(rows =>
        {
            for (var y = 0; y < rows.Height; y++)
            {
                rows.GetRowSpan(y)[..20].Fill(y < 20 ? red : green);
                rows.GetRowSpan(y)[20..].Fill(y < 20 ? blue : yellow);
            }
        });
        using var stream = new MemoryStream();
        image.SaveAsPng(stream);
        return stream.ToArray();
    }

    static ParsedDocument Document(string kind, string geometry, string placed)
    {
        var properties = $"""<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{geometry}""";
        var blip = $"""<a:blip r:embed="rIdPicture"/>{placed}""";
        var shape = $"<wps:wsp><wps:cNvSpPr/><wps:spPr>{properties}<a:blipFill>{blip}</a:blipFill></wps:spPr><wps:bodyPr/></wps:wsp>";
        return kind switch
        {
            wordShape => Word(shape),
            shapeInHeader => Word(shape, inHeader: true),
            shapeBehindInHeader => Word(shape, behind: true, inHeader: true),
            shapeBehind => Word(shape, behind: true),
            grouped => Word(Group(shape)),
            groupedBehind => Word(Group(shape), behind: true),
            wordPicture => Word($"""<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>{blip}</pic:blipFill><pic:spPr>{properties}</pic:spPr></pic:pic>"""),
            slideShape => Slide($"""<p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{properties}<a:blipFill>{blip}</a:blipFill></p:spPr></p:sp>"""),
            _ => Slide($"""<p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>{blip}</p:blipFill><p:spPr>{properties}</p:spPr></p:pic>""")
        };
    }

    static string Group(string shape) =>
        $"""<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm></wpg:grpSpPr>{shape}</wpg:wgp>""";

    static ParsedDocument Slide(string shape)
    {
        using var stream = TestDeck.Build(new TestSlide(shape)
        {
            Picture = Quarters()
        });
        return PowerPointConverter.Parse(stream, null);
    }

    static ParsedDocument Word(string graphic, bool inline = false, bool behind = false, bool inHeader = false)
    {
        const string namespaces =
            $"""xmlns:a="{drawing}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" """;
        var kind = graphic[..4] switch
        {
            "<pic" => "http://schemas.openxmlformats.org/drawingml/2006/picture",
            "<wpg" => "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
            _ => "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        };
        var body = $"""<wp:docPr id="1" name="Drawing"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="{kind}">{graphic}</a:graphicData></a:graphic>""";
        const string extent = """<wp:extent cx="2540000" cy="1270000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>""";
        var placed = inline
            ? $"""<wp:inline distT="0" distB="0" distL="0" distR="0">{extent}{body}</wp:inline>"""
            : $"""
               <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="{(behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
               <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
               {extent}<wp:wrapNone/>{body}</wp:anchor>
               """;

        var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            using var picture = new MemoryStream(Quarters());
            var content = $"<w:p><w:r><w:drawing>{placed}</w:drawing></w:r></w:p>";
            if (inHeader)
            {
                var header = main.AddNewPart<HeaderPart>("rIdHeader");
                header.AddImagePart(ImagePartType.Png, "rIdPicture").FeedData(picture);
                header.Header = [with($"<w:hdr {namespaces}>{content}</w:hdr>")];
                content = """<w:p/><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>""";
            }
            else
            {
                main.AddImagePart(ImagePartType.Png, "rIdPicture").FeedData(picture);
            }

            main.Document = [with($"<w:document {namespaces}><w:body>{content}</w:body></w:document>")];
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }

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
                    await Assert.That(off).IsLessThan(3).Because($"{painter} has {pixel} at {x}, {y}");
                }
            }
        }
    }

    // From 80 to 200 across and 40 to 100 down, and so centred on 140 and 70: over the box, on 100 and 50
    [Test]
    [Arguments(wordShape)]
    [Arguments(wordPicture)]
    [Arguments(shapeBehind)]
    [Arguments(shapeInHeader)]
    [Arguments(shapeBehindInHeader)]
    [Arguments(grouped)]
    [Arguments(groupedBehind)]
    [Arguments(slideShape)]
    [Arguments(slidePicture)]
    public async Task A_picture_runs_over_what_is_filled(string kind) =>
        await Colors(
            Document(kind, Aside(40, 100), stretched),
            (40, 20, white), (120, 60, red), (160, 60, blue), (120, 80, green), (160, 80, yellow));

    // One in a line of text is cut and cropped as one that floats
    [Test]
    public async Task A_picture_in_a_line_runs_over_what_is_filled()
    {
        var picture = $"""<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPicture"/>{stretched}</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{Aside(40, 100)}</pic:spPr></pic:pic>""";

        var run = Word(picture, inline: true).Elements.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Single(_ => _.InlineImageData != null);

        await Assert.That(run.InlineImageCrop!.Left).IsEqualTo(-2 / 3d).Within(1e-6);
        await Assert.That(run.InlineImageCrop!.Right).IsEqualTo(0).Within(1e-6);
    }

    [Test]
    public async Task A_shape_of_a_group_in_a_line_is_filled_the_same()
    {
        var shape = $"""<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{Aside(40, 100)}<a:blipFill><a:blip r:embed="rIdPicture"/>{stretched}</a:blipFill></wps:spPr><wps:bodyPr/></wps:wsp>""";

        var group = Word(Group(shape), inline: true).Elements.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!;

        await Assert.That(group.Shapes.Single().ImageCrop!.Left).IsEqualTo(-2 / 3d).Within(1e-6);
        await Assert.That(group.Shapes.Single().ImageCrop!.Right).IsEqualTo(0).Within(1e-6);
    }

    // The tiles are 30 square. From the near corner of what is filled, 80 across and 40 down; and to the far
    // corner of one that ends 120 across and 60 down, where the box's own is 200 and 100
    [Test]
    [Arguments(wordShape)]
    [Arguments(shapeBehind)]
    [Arguments(grouped)]
    [Arguments(groupedBehind)]
    [Arguments(slideShape)]
    public async Task Tiles_are_aligned_in_what_is_filled(string kind)
    {
        await Colors(
            Document(kind, Aside(40, 100), Tile("tl")),
            (85, 45, red), (100, 45, blue), (85, 60, green), (115, 45, red));
        await Colors(
            Document(kind, Aside(0, 60), Tile("br")),
            (100, 35, red), (110, 35, blue), (100, 50, green), (110, 50, yellow));
    }

    static string Tile(string alignment) =>
        $"""<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="{alignment}"/>""";

    // A half of the picture, in the middle of the box: that half shows there, and the box sees a half more on
    // either side of it
    [Test]
    public async Task What_is_filled_folds_into_the_crop()
    {
        var own = BlipReader.ReadCrop(new A.BlipFill($"""<a:blipFill xmlns:a="{drawing}"><a:srcRect l="50000"/></a:blipFill>"""));

        var crop = BlipReader.OverOutline(own, [[(0.25, 0), (0.75, 0), (0.75, 1), (0.25, 1)]])!;

        await Assert.That(crop.Left).IsEqualTo(0.25).Within(1e-9);
        await Assert.That(crop.Right).IsEqualTo(-0.25).Within(1e-9);
        await Assert.That(crop.Top).IsEqualTo(0);
    }

    // An outline that fills its box but for the chords of its curves leaves a picture the crop it has
    [Test]
    public async Task An_outline_of_the_whole_box_crops_nothing()
    {
        IReadOnlyList<IReadOnlyList<(double X, double Y)>> whole = [[(0.0004, 0), (1, 0.0002), (0.9996, 1), (0.0004, 1)]];
        var own = new ImageCrop
        {
            Left = 0.25
        };

        await Assert.That(BlipReader.OverOutline(null, whole)).IsNull();
        await Assert.That(BlipReader.OverOutline(own, whole)).IsEqualTo(own);
    }
}
