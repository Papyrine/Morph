using SixLabors.ImageSharp;
using SixLabors.ImageSharp.PixelFormats;
using A = OfficeOpenXml.Drawing;

/// <summary>
/// A picture cut to an outline and a shape filled with one, each 200 by 100pt in the page's corner: what the
/// picture runs over and where the line round it lies, read off PowerPoint 16, Word 16 and Excel 16, which
/// agree (2026-12-24).
/// </summary>
public class PictureFilledShapeTests
{
    const string wordShape = "Word shape";
    const string wordPicture = "Word picture";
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

    static ParsedDocument Document(string kind, string geometry, string placed, string line = "", string turn = "", string slot = "", string effect = "")
    {
        var properties = $"""<a:xfrm{turn}><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{geometry}""";
        var blip = $"""<a:blip r:embed="rIdPicture">{effect}</a:blip>{placed}""";
        var shape = $"<wps:wsp><wps:cNvSpPr/><wps:spPr>{properties}<a:blipFill>{blip}</a:blipFill>{line}</wps:spPr><wps:bodyPr/></wps:wsp>";
        return kind switch
        {
            wordShape => Word(shape),
            shapeInCell => Word(shape, inCell: true),
            shapeInHeader => Word(shape, inHeader: true),
            shapeBehindInHeader => Word(shape, behind: true, inHeader: true),
            shapeBehind => Word(shape, behind: true),
            grouped => Word(Group(shape)),
            groupedBehind => Word(Group(shape), behind: true),
            wordPicture => Word($"""<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>{blip}</pic:blipFill><pic:spPr>{properties}{line}</pic:spPr></pic:pic>"""),
            slideShape => Slide($"""<p:sp><p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{properties}<a:blipFill>{blip}</a:blipFill>{line}</p:spPr></p:sp>"""),
            _ => Slide(
                $"""<p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr/><p:nvPr>{picturePlaceholder}</p:nvPr></p:nvPicPr><p:blipFill>{blip}</p:blipFill><p:spPr>{properties}{line}</p:spPr></p:pic>""",
                $"""<p:sp><p:nvSpPr><p:cNvPr id="5" name="Slot"/><p:cNvSpPr/><p:nvPr>{picturePlaceholder}</p:nvPr></p:nvSpPr><p:spPr>{slot}</p:spPr></p:sp>""")
        };
    }

    const string picturePlaceholder = """<p:ph type="pic" idx="13"/>""";

    static string Group(string shape) =>
        $"""<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="1270000"/></a:xfrm></wpg:grpSpPr>{shape}</wpg:wgp>""";

    static ParsedDocument Slide(string shape, string layoutShape = "")
    {
        using var stream = TestDeck.Build(new TestSlide(shape)
        {
            LayoutShapes = layoutShape,
            Picture = Quarters()
        });
        return PowerPointConverter.Parse(stream, null);
    }

    static ParsedDocument Word(string graphic, bool inline = false, bool behind = false, bool inCell = false, bool inHeader = false)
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
            // In the line, with room for what is drawn past it: the paragraph's spacing is as far as Word shows it
            var spacing = inline ? """<w:pPr><w:spacing w:before="480" w:after="480"/></w:pPr>""" : "";
            var content = $"<w:p>{spacing}<w:r><w:drawing>{placed}</w:drawing></w:r></w:p>";
            if (inCell)
            {
                content = $"""<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{content}</w:tc></w:tr></w:tbl><w:p/>""";
            }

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
        await Assert.That(run.InlineImageCrop.Right).IsEqualTo(0).Within(1e-6);
    }

    [Test]
    public async Task A_shape_of_a_group_in_a_line_is_filled_the_same()
    {
        var shape = $"""<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{Aside(40, 100)}<a:blipFill><a:blip r:embed="rIdPicture"/>{stretched}</a:blipFill></wps:spPr><wps:bodyPr/></wps:wsp>""";

        var group = Word(Group(shape), inline: true).Elements.OfType<ParagraphElement>().SelectMany(_ => _.Runs).Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!;

        var filled = (FloatingShapeElement) group.Members.Single().Element;
        await Assert.That(filled.ImageCrop!.Left).IsEqualTo(-2 / 3d).Within(1e-6);
        await Assert.That(filled.ImageCrop.Right).IsEqualTo(0).Within(1e-6);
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

    const string shapeInCell = "Word shape in a cell";
    const string shapeInHeader = "Word shape in a header";
    const string shapeBehindInHeader = "Word shape behind the text of a header";
    const string box = """<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";
    const string ellipse = """<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>""";
    const string line = """<a:ln w="254000"><a:solidFill><a:srgbClr val="FF00FF"/></a:solidFill></a:ln>""";
    const string quarterTurn = """ rot="5400000" """;
    static readonly Rgba32 magenta = new(255, 0, 255);

    // Centred on the outline, as any shape's: 10 points of its 20 inside the box
    [Test]
    [Arguments(wordShape)]
    [Arguments(shapeBehind)]
    [Arguments(slideShape)]
    public async Task The_line_of_a_shape_lies_on_its_picture(string kind)
    {
        await Colors(
            Document(kind, box, stretched, line),
            (3, 25, magenta), (208, 25, magenta), (13, 25, red), (187, 25, blue), (13, 75, green));

        // Round the path without a fill too, which ends 120 across and 60 down
        await Colors(
            Document(kind, Aside(40, 100), stretched, line),
            (113, 20, magenta), (127, 20, magenta), (60, 20, white), (150, 33, magenta), (150, 47, magenta), (134, 55, red), (180, 55, blue));
    }

    [Test]
    [Arguments(wordShape)]
    [Arguments(shapeInCell)]
    [Arguments(shapeInHeader)]
    public async Task A_picture_shapes_line_is_drawn_wherever_it_stands(string kind)
    {
        foreach (var (painter, page) in ShapePainters.Draw(Document(kind, box, stretched, line), 72))
        {
            using (page)
            {
                var found = page.Pixels.Count(_ => _ is {Red: 255, Green: 0, Blue: 255});
                await Assert.That(found).IsGreaterThan(1000).Because(painter);
            }
        }
    }

    // All of it outside the picture, whose edge is its box, the ellipse in it or the filled square of a freeform
    [Test]
    [Arguments(wordPicture)]
    [Arguments(slidePicture)]
    public async Task The_line_of_a_picture_lies_outside_it(string kind)
    {
        await Colors(
            Document(kind, box, stretched, line),
            (2, 25, red), (197, 25, blue), (203, 25, magenta), (217, 25, magenta), (223, 25, white), (100, 103, magenta), (100, 117, magenta));
        await Colors(
            Document(kind, ellipse, stretched, line),
            (195, 44, blue), (204, 44, magenta), (215, 44, magenta), (224, 44, white), (90, 95, green), (90, 104, magenta), (90, 116, magenta), (90, 124, white));
        await Colors(
            Document(kind, Aside(0, 60), stretched, line),
            (3, 10, red), (116, 10, blue), (124, 10, magenta), (136, 10, magenta), (144, 10, white), (50, 64, magenta), (50, 84, white));
    }

    [Test]
    public async Task The_line_of_a_cut_picture_in_a_line_of_text_lies_outside_it()
    {
        var picture = $"""<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPicture"/>{stretched}</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>{ellipse}{line}</pic:spPr></pic:pic>""";

        // Where the picture's left end is: the first magenta of the row across its middle
        foreach (var (painter, page) in ShapePainters.Draw(Word(picture, inline: true), 72))
        {
            using (page)
            {
                var drawn = page.Pixels.Select((color, index) => (color, index)).Where(_ => _.color is {Red: 255, Green: 0, Blue: 255}).Select(_ => _.index).ToList();
                var across = drawn.Max(_ => _ % page.Width) - drawn.Min(_ => _ % page.Width) + 1;
                var down = drawn[^1] / page.Width - drawn[0] / page.Width + 1;
                await Assert.That(across).IsBetween(237, 241).Because(painter);
                await Assert.That(down).IsBetween(137, 141).Because(painter);
            }
        }
    }

    // The half of the box below the line from its near corner to its far one, so that the picture runs over the
    // whole box and what is beside the outline is white for the cut alone. A quarter round about the box's middle,
    // 100 and 50, the top of the picture is to the right.
    [Test]
    [Arguments(wordShape)]
    [Arguments(wordPicture)]
    [Arguments(slideShape)]
    [Arguments(slidePicture)]
    public async Task A_turned_picture_is_cut(string kind) =>
        await Colors(
            Document(kind, corner, stretched, turn: quarterTurn),
            (105, 10, red), (70, 30, green), (60, 80, yellow), (90, 100, white), (125, 125, white));

    static readonly string corner = ShapeFiles.Geometry(
        $"""<a:path w="100" h="100">{ShapeFiles.Contour(true, (0, 0), (100, 100), (0, 100))}</a:path>""");

    // The cut stands inside the turn, and so turns with the picture
    [Test]
    public async Task The_svg_cuts_a_turned_picture()
    {
        var markup = ShapePainters.Svg(Document(slidePicture, corner, stretched, turn: quarterTurn));

        await Assert.That(markup).Matches(
            """<g transform="rotate\(90 100 50\)[^>]*><clipPath id="([^"]*)"><path clip-rule="evenodd" d="[^"]*"/></clipPath><g clip-path="url\(#\1\)"><image """);
    }

    // Tiles and a greyed picture are drawn to pixels, which are the turned box's: 50 to 150 across and -50 to 150
    // down, cut from its upper right corner to its lower left one
    [Test]
    public async Task The_svg_cuts_and_turns_what_it_draws_to_pixels()
    {
        var cut = ShapePainters.SvgPage(Document(wordShape, corner, Tile("tl"), turn: quarterTurn));
        using var tiles = Image.Load<Rgba32>(cut.Images.Single());

        byte Opacity(double across, double down) => tiles[(int) (across * tiles.Width), (int) (down * tiles.Height)].A;
        await Assert.That(tiles.Height).IsEqualTo(2 * tiles.Width).Within(1);
        await Assert.That(Opacity(0.2, 0.4)).IsEqualTo((byte) 255);
        await Assert.That(Opacity(0.1, 0.65)).IsEqualTo((byte) 255);
        await Assert.That(Opacity(0.4, 0.75)).IsEqualTo((byte) 0);
        await Assert.That(Opacity(0.75, 0.9)).IsEqualTo((byte) 0);

        await Assert.That(ShapePainters.Svg(Document(slidePicture, box, stretched, line, quarterTurn, effect: "<a:grayscl/>")))
            .Contains("""<rect transform="rotate(90 100 50)" x="-10" y="-10" width="220" height="120" """);
    }

    [Test]
    [Arguments(wordShape)]
    [Arguments(slideShape)]
    public async Task Turned_tiles_are_cut(string kind) =>
        await Colors(
            Document(kind, Aside(40, 100), Tile("tl"), turn: quarterTurn),
            (130, 60, white), (105, 35, red), (105, 50, blue), (90, 35, green), (105, 65, red));

    [Test]
    [Arguments(wordPicture)]
    [Arguments(slidePicture)]
    public async Task A_turned_pictures_line_turns_with_it(string kind)
    {
        await Colors(
            Document(kind, box, stretched, line, quarterTurn),
            (145, 30, red), (155, 60, magenta), (165, 60, magenta), (175, 60, white), (45, 60, magenta), (25, 60, white), (100, 165, magenta), (210, 60, white));
        await Colors(
            Document(kind, Aside(40, 100), stretched, line, quarterTurn),
            (105, 60, red), (115, 60, magenta), (125, 60, magenta), (135, 60, white), (45, 60, magenta), (80, 165, magenta), (80, 175, white));
    }

    [Test]
    [Arguments(wordPicture)]
    [Arguments(slidePicture)]
    public async Task A_mirrored_picture_is_cut(string kind) =>
        await Colors(
            Document(kind, corner, stretched, turn: """ flipH="1" """),
            (140, 45, red), (120, 80, green), (70, 90, yellow), (50, 60, white), (50, 25, white));

    // At 40% over white
    [Test]
    public async Task A_slide_pictures_line_keeps_its_opacity()
    {
        var pale = line.Replace("""<a:srgbClr val="FF00FF"/>""", """<a:srgbClr val="FF00FF"><a:alpha val="40000"/></a:srgbClr>""");

        await Colors(Document(slidePicture, box, stretched, pale), (210, 25, new(255, 153, 255)));
    }

    // The slot of the slide's layout has a line, which a picture put in it takes when it names none (the four on
    // the eleventh slide of the memo deck)
    [Test]
    public async Task A_slide_picture_takes_the_line_of_its_slot()
    {
        await Colors(Document(slidePicture, box, stretched, slot: line), (210, 25, magenta));
        await Colors(Document(slidePicture, box, stretched, "<a:ln><a:noFill/></a:ln>", slot: line), (210, 25, white));
    }

    [Test]
    [Arguments(wordPicture)]
    [Arguments(slidePicture)]
    public async Task A_page_draws_the_line_as_an_outline(string kind)
    {
        static string Picture(ParsedDocument document)
        {
            var html = HtmlExporter.Export(document, new());
            return html[html.IndexOf("<img", StringComparison.Ordinal)..];
        }

        await Assert.That(Picture(Document(kind, box, stretched, line.Replace("</a:ln>", """<a:miter lim="800000"/></a:ln>""")))).Contains("; outline: 20pt solid #ff00ff");
        await Assert.That(Picture(Document(kind, ellipse, stretched, line))).Contains("; border-radius: 50%; outline: 20pt solid #ff00ff");
        await Assert.That(Picture(Document(kind, box, stretched))).DoesNotContain("outline:");

        // CSS has no outline with round corners
        var rounded = HtmlExporter.Export(Document(kind, box, stretched, line), new());
        await Assert.That(rounded).DoesNotContain("<img");
        await Assert.That(rounded).Contains("stroke-linejoin=\"round\"");
    }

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
