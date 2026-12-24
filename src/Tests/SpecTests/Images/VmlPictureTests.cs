/// <summary>
/// The pictures of VML (<c>w:pict</c>, <c>v:imagedata</c>), which is how Word wrote every picture before 2007: read
/// and placed as Word 16 does (its PDF, 2026-12-25). They were not drawn at all, but for the preview of an OLE
/// object and the watermark of a header.
/// </summary>
public class VmlPictureTests
{
    static readonly Rgba32 red = new(255, 0, 0);
    static readonly Rgba32 blue = new(0, 0, 255);
    static readonly Rgba32 green = new(0, 255, 0);
    static readonly Rgba32 white = new(255, 255, 255);

    // Red on the left, blue at the top right and nothing under that
    static byte[] Emf { get; } = new EmfBuilder()
        .Fill(0x0000FF)
        .Rectangle(0, 0, 500, 1001)
        .Fill(0xFF0000)
        .Rectangle(500, 0, 1001, 500)
        .Build();

    static byte[] Png { get; } = PicturePainters.Png(200, 120, (x, y) => x < 100 ? red : y < 60 ? blue : new(0, 0, 0, 0));

    // The frame Word gives a picture, which is neither filled nor lined
    const string frame = """<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"/>""";

    static string Shape(string style = "", string attributes = "", string data = "", string kind = "shape", string size = "width:100pt;height:60pt", string inside = "") =>
        $"""<v:{kind} id="p1"{(kind == "shape" ? " type=\"#_x0000_t75\"" : "")} style="{size};{style}" {attributes}><v:imagedata r:id="rIdPicture" o:title="A picture" {data}/>{inside}</v:{kind}>""";

    static string Pict(string shapes) =>
        $"<w:r><w:pict>{frame}{shapes}</w:pict></w:r>";

    static string Text(string text) =>
        $"<w:r><w:t>{text}</w:t></w:r>";

    static ParsedDocument Document(string shapes, byte[]? picture = null) =>
        PictureFiles.Document(picture ?? Emf, $"<w:p>{Pict(shapes)}</w:p>");

    static string Group(string style, string shapes) =>
        $"""<v:group style="{style}" coordorigin="100,100" coordsize="2000,1000">{shapes}</v:group>""";

    // In the coordinates of the group's
    static string Member(int left, int top, int width, int height, string style = "") =>
        Shape(style, size: $"position:absolute;left:{left};top:{top};width:{width};height:{height}");

    static async Task AssertPixels(ParsedDocument document, params (int X, int Y, Rgba32 Color)[] pixels)
    {
        foreach (var (painter, page) in PicturePainters.Draw(document))
        {
            foreach (var (x, y, color) in pixels)
            {
                var pixel = page[x, y];
                var off = Math.Max(Math.Abs(pixel.R - color.R), Math.Max(Math.Abs(pixel.G - color.G), Math.Abs(pixel.B - color.B)));
                await Assert.That(off).IsLessThanOrEqualTo(2).Because($"{painter} at {x}, {y} is {pixel} for {color}");
            }
        }
    }

    static Run Inline(ParsedDocument document) =>
        document.Elements.Paragraphs().Runs().Single(_ => _.InlineImageData != null);

    static FloatingImageElement Floating(ParsedDocument document) =>
        document.Elements.OfType<FloatingImageElement>().Single();

    [Test]
    public async Task One_in_the_line_is_drawn()
    {
        foreach (var picture in new[] {Emf, Png})
        {
            await AssertPixels(Document(Shape(), picture), (22, 22, red), (68, 78, red), (72, 22, blue), (118, 48, blue), (72, 52, white), (118, 78, white), (18, 50, white), (122, 30, white));
        }

        var run = Inline(Document(Shape()));
        await Assert.That((run.InlineImageWidthPoints, run.InlineImageHeightPoints, run.InlineImageDescription)).IsEqualTo((100, 60, "A picture"));
        await Assert.That(run.InlineImageUncut).IsTrue();
    }

    [Test]
    public async Task One_that_floats_is_drawn_where_its_style_says()
    {
        const string placed = "position:absolute;margin-left:30pt;margin-top:40pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page";
        var document = Document(Shape(placed));
        await AssertPixels(document, (32, 42, red), (78, 98, red), (82, 42, blue), (128, 68, blue), (82, 72, white), (28, 50, white));
        await Assert.That(Floating(document).BehindText).IsFalse();
        await Assert.That(Floating(Document(Shape($"{placed};z-index:-3"))).BehindText).IsTrue();

        // A hidden one is not drawn where it floats, and is in the line
        await Assert.That(Document(Shape($"{placed};visibility:hidden")).Elements.OfType<FloatingImageElement>()).IsEmpty();
        await Assert.That(Inline(Document(Shape("visibility:hidden"))).InlineImageData).IsNotNull();
    }

    [Test]
    public async Task It_is_cropped()
    {
        // In 65536ths, and as a share
        await AssertPixels(Document(Shape(data: "cropleft=\"32768f\"")), (22, 22, blue), (118, 48, blue), (22, 52, white));
        await AssertPixels(Document(Shape(data: "cropleft=\".5\"")), (22, 22, blue), (118, 48, blue), (22, 52, white));
        await AssertPixels(Document(Shape(data: "cropleft=\"-65536f\"")), (22, 50, white), (68, 50, white), (72, 50, red), (97, 22, blue));

        // One that leaves nothing, and one that is no number
        await Assert.That(Inline(Document(Shape(data: "cropleft=\".6\" cropright=\".4\""))).InlineImageCrop).IsNull();
        await Assert.That(Inline(Document(Shape(data: "cropleft=\"NaN\" croptop=\"wide\""))).InlineImageCrop).IsNull();
        await Assert.That(Inline(Document(Shape(data: "cropleft=\"-1e300\""))).InlineImageCrop!.Left).IsEqualTo(-10);
    }

    [Test]
    [Arguments("rotation:30", 30, false, false)]
    [Arguments("rotation:1966080fd", 30, false, false)]
    [Arguments("flip:x", 0, true, false)]
    [Arguments("flip:y", 0, false, true)]
    [Arguments("flip:x y;rotation:30", 30, true, true)]
    // VML turns it before it mirrors it
    [Arguments("flip:x;rotation:30", -30, true, false)]
    [Arguments("rotation:lots", 0, false, false)]
    public async Task Its_turn_and_its_flips_are_read(string style, double degrees, bool horizontal, bool vertical)
    {
        var run = Inline(Document(Shape(style)));
        await Assert.That((run.InlineImageRotationDegrees, run.InlineImageFlipHorizontal, run.InlineImageFlipVertical)).IsEqualTo((degrees, horizontal, vertical));
    }

    [Test]
    public async Task A_floating_one_is_turned_about_its_middle()
    {
        const string placed = "position:absolute;margin-left:50pt;margin-top:50pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page";
        await AssertPixels(Document(Shape($"{placed};rotation:90")), (72, 32, red), (128, 78, red), (128, 82, blue), (102, 128, blue), (98, 82, white), (55, 80, white));

        // Its left at its right, and then a quarter turn the other way
        await AssertPixels(Document(Shape($"{placed};flip:x;rotation:90")), (72, 32, red), (128, 78, red), (72, 82, blue), (98, 128, blue), (102, 82, white), (55, 80, white));
    }

    [Test]
    // The room a 200 by 100pt one takes, by Word, and where its middle is in it
    [Arguments(30, 223.2, 186.6, 100, 50)]
    [Arguments(-30, 223.2, 186.6, 100, 50)]
    [Arguments(45, 212.1, 212.1, 50, 100)]
    [Arguments(90, 100, 200, 50, 100)]
    [Arguments(180, 200, 100, 100, 50)]
    public async Task A_turned_one_in_the_line_takes_the_room_of_its_bounds(double turn, double width, double height, double middleX, double middleY)
    {
        var document = PictureFiles.Document(
            Emf,
            $"<w:p>{Pict(Shape(string.Create(CultureInfo.InvariantCulture, $"rotation:{turn}"), size: "width:200pt;height:100pt"))}{Text("after")}</w:p>");
        var page = new Fragmenter(LayoutTestFonts.Measurer).Layout(document.Elements, document.PageSettings).Pages[0];
        var line = page.Items.OfType<PlacedLine>().First(_ => _.Runs.Count > 0);
        var picture = line.Images.Single();

        // Text stands at a whole pixel of 120 to the inch
        await Assert.That(line.Runs[0].X - 20).IsEqualTo((float) width).Within(0.61f);
        await Assert.That(line.Baseline - line.Y).IsEqualTo((float) height).Within(0.1f);
        await Assert.That(picture.X + picture.Width / 2 - 20).IsEqualTo((float) middleX).Within(0.1f);
        await Assert.That(picture.Y + picture.Height / 2 - line.Y).IsEqualTo((float) middleY).Within(0.1f);
    }

    [Test]
    public async Task Neither_its_line_nor_its_paragraph_cuts_it()
    {
        // 60pt tall with its foot 24pt down a line of 30, after one of 100. A DrawingML one shows the lowest 24.
        var first = Exact(2000);
        var second = Exact(600);
        await AssertPixels(PictureFiles.Document(Emf, $"<w:p>{first}</w:p><w:p>{second}{Pict(Shape())}</w:p>"), (40, 90, red), (40, 140, red), (100, 90, blue));
        await AssertPixels(PictureFiles.Document(Emf, $"<w:p>{first}</w:p><w:p>{second}{PictureFiles.InlineRun()}</w:p>"), (40, 90, white), (40, 140, red), (100, 90, white));

        // Turned a quarter, it reaches down out of its line from the top of that
        foreach (var picture in new[] {Emf, Png})
        {
            await AssertPixels(PictureFiles.Document(picture, $"<w:p>{second}{Pict(Shape("rotation:90"))}</w:p>"), (22, 22, red), (78, 68, red), (78, 72, blue), (52, 118, blue), (48, 118, white));
        }

        static string Exact(int twips) =>
            $"""<w:pPr><w:spacing w:before="0" w:after="0" w:line="{twips}" w:lineRule="exact"/></w:pPr>""";
    }

    [Test]
    public async Task It_is_recoloured()
    {
        // Red's luminance is 54 and blue's 18
        await AssertPixels(Document(Shape(data: "grayscale=\"t\"")), (40, 50, new(54, 54, 54)), (100, 30, new(18, 18, 18)));
        await AssertPixels(Document(Shape(data: "bilevel=\"t\"")), (40, 50, new(0, 0, 0)), (100, 60, white));

        // The washout Word writes, which is DrawingML's brightness of 70% and contrast of -70%
        await AssertPixels(Document(Shape(data: "gain=\"19661f\" blacklevel=\"22938f\"")), (40, 50, new(255, 205, 205)), (100, 30, new(205, 205, 255)));

        // A contrast above one: channels at either end stay there
        await AssertPixels(Document(Shape(data: "gain=\"2\"")), (40, 50, red));
        await AssertPixels(Document(Shape(data: "grayscale=\"t\" gain=\"1.2\"")), (40, 50, new(39, 39, 39)), (100, 30, new(0, 0, 0)));
        await Assert.That(Inline(Document(Shape(data: "gain=\"1\" blacklevel=\"0\" grayscale=\"f\""))).InlineImageRecolor).IsNull();

        // The colour set to be clear is, but in a metafile, which Word draws all the same
        const string clear = "chromakey=\"#0000ff\"";
        await AssertPixels(Document(Shape(data: clear), Png), (40, 50, red), (100, 30, white));
        await AssertPixels(Document(Shape(data: clear)), (40, 50, red), (100, 30, blue));
    }

    [Test]
    public async Task An_oval_and_a_rounded_box_cut_it()
    {
        await AssertPixels(Document(Shape(kind: "oval", attributes: "filled=\"f\"")), (23, 23, white), (23, 77, white), (117, 23, white), (23, 50, red), (68, 22, red), (116, 48, blue));

        // Corners of a half of its shorter side, and none
        await AssertPixels(Document(Shape(kind: "roundrect", attributes: "filled=\"f\" arcsize=\"32768f\"")), (23, 23, white), (117, 23, white), (52, 22, red), (22, 50, red));
        await AssertPixels(Document(Shape(kind: "roundrect", attributes: "filled=\"f\" arcsize=\"0\"")), (21, 21, red), (118, 21, blue));

        // A fifth where it does not say: 12pt here
        var corner = Inline(Document(Shape(kind: "roundrect", attributes: "filled=\"f\""))).InlineImageClipSubpaths!.Single();
        await Assert.That(corner.Where(_ => _.X < 1e-6).Min(_ => _.Y) * 60).IsEqualTo(12).Within(0.01);
    }

    [Test]
    public async Task The_line_of_one_that_floats_is_drawn()
    {
        const string placed = "position:absolute;margin-left:50pt;margin-top:50pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page";
        const string line = "stroked=\"t\" strokecolor=\"lime\" strokeweight=\"8pt\" filled=\"f\"";

        // Round the frame of a picture, and about the edge of a box
        await AssertPixels(Document(Shape(placed, line)), (44, 80, green), (156, 80, green), (100, 44, green), (52, 80, red));
        await AssertPixels(Document(Shape(placed, line, kind: "rect")), (44, 80, white), (48, 80, green), (52, 80, green), (56, 80, red));

        // One in the line has none
        await AssertPixels(Document(Shape(attributes: line)), (16, 50, white), (22, 50, red));
        await Assert.That(Floating(Document(Shape(placed))).Outline).IsNull();
    }

    [Test]
    public async Task What_a_metafile_leaves_clear_shows_the_shape_s_fill()
    {
        const string filled = "stroked=\"f\" fillcolor=\"lime\"";
        await AssertPixels(Document(Shape(attributes: filled, kind: "rect")), (40, 50, red), (100, 30, blue), (100, 60, green));
        await AssertPixels(Document(Shape(attributes: filled, kind: "rect", data: "cropleft=\"-1\"")), (40, 50, green), (80, 50, red), (110, 60, green));
        await AssertPixels(Document(Shape(attributes: "filled=\"f\"", kind: "rect")), (100, 60, white));
    }

    [Test]
    public async Task The_pictures_of_a_group_are_drawn()
    {
        // 200 by 100pt for 2000 by 1000, from 100, 100: one of 100 by 60 in its corner and one of 50 by 30 under it
        const string size = "width:200pt;height:100pt";
        var members = Member(100, 100, 1000, 600) + Member(1100, 800, 500, 300);
        (int, int, Rgba32)[] drawn = [(2, 2, red), (48, 58, red), (52, 2, blue), (98, 28, blue), (52, 32, white), (102, 72, red), (123, 98, red), (128, 72, blue), (148, 88, white), (102, 68, white)];

        await AssertPixels(Document(Group(size, members)), At(20, 20));
        await AssertPixels(Document(Group($"position:absolute;margin-left:30pt;margin-top:40pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;{size}", members)), At(30, 40));

        // One in the line takes its own room there
        var run = Document(Group(size, members)).Elements.Paragraphs().Runs().Single(_ => _.InlineShapeGroup != null);
        await Assert.That((run.InlineImageWidthPoints, run.InlineImageHeightPoints, run.InlineShapeGroup!.Members.Count)).IsEqualTo((200, 100, 2));

        (int, int, Rgba32)[] At(int x, int y) =>
            [.. drawn.Select(_ => (_.Item1 + x, _.Item2 + y, _.Item3))];
    }

    [Test]
    public async Task A_group_in_another_and_the_turns_of_both_place_a_picture()
    {
        const string size = "width:200pt;height:100pt";

        // The inner group's 1000 by 500 over the outer one's right half, from its corner: 100 by 50pt
        var nested = Group(size, $"""<v:group style="position:absolute;left:1100;top:100;width:1000;height:500" coordorigin="0,0" coordsize="10,10">{Member(0, 0, 10, 10)}</v:group>""");
        await AssertPixels(Document(nested), (122, 22, red), (168, 68, red), (172, 22, blue), (218, 43, blue), (172, 48, white), (118, 40, white));

        // Turned half way round, the corner's picture is in the opposite one, upside down
        await AssertPixels(Document(Group($"{size};rotation:180", Member(100, 100, 1000, 600))), (218, 118, red), (172, 62, red), (168, 118, blue), (122, 92, blue), (122, 62, white), (100, 30, white));

        // Mirrored, in the corner across
        await AssertPixels(Document(Group($"{size};flip:x", Member(100, 100, 1000, 600))), (218, 22, red), (172, 78, red), (168, 22, blue), (122, 48, blue), (122, 78, white));
        await AssertPixels(Document(Group(size, Member(100, 100, 1000, 600, "flip:y"))), (22, 22, red), (118, 78, blue), (72, 22, white));
    }

    [Test]
    public async Task Text_goes_round_one_that_floats()
    {
        const string placed = "position:absolute;margin-left:0;margin-top:0;mso-wrap-distance-right:9pt";
        const string square = """<w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="square"/>""";
        const string size = "width:80pt;height:40pt";

        // One alone, one of an object, and a group, whose whole box it keeps clear of and not of each picture in it
        await AssertClear(Shape(placed, size: size, inside: square), 80);
        await AssertClear(Shape(placed, size: size, inside: square) + """<o:OLEObject Type="Embed" ProgID="Excel.Chart.8" ShapeID="p1"/>""", 80);
        await AssertClear(Group($"{placed};{size}", Member(100, 100, 500, 1000) + Member(700, 100, 500, 500) + square), 80);

        // With nothing said of the text, it runs over it
        var over = Paragraph(Shape(placed, size: size));
        await Assert.That(over.Wraps).IsNull();

        static ParagraphElement Paragraph(string shapes) =>
            Read(shapes).Elements.Paragraphs().Single();

        static ParsedDocument Read(string shapes) =>
            PictureFiles.Document(Emf, $"<w:p>{Pict(shapes)}{Text("Beside it")}</w:p>");

        static async Task AssertClear(string shapes, double width)
        {
            var area = Paragraph(shapes).Wraps!.Single();
            await Assert.That((area.Wrap, area.WidthPoints, area.HeightPoints, area.DistanceRightPoints)).IsEqualTo((WrapType.Square, width, 40, 9));

            var line = WrapProbe.Layout(Read(shapes))[0].Items.OfType<PlacedLine>().First(_ => _.Runs.Count > 0);
            await Assert.That(line.Runs[0].X).IsEqualTo(20 + (float) width + 9).Within(0.5f);
        }
    }

    [Test]
    public async Task It_stands_at_its_place_in_the_run()
    {
        var picture = $"<w:pict>{frame}{Shape()}</w:pict>";
        var drawing = PictureFiles.InlineRun().Replace("<w:r>", "").Replace("</w:r>", "");
        var runs = PictureFiles.Document(Emf, $"<w:p><w:r><w:t>one</w:t>{picture}<w:t>two</w:t>{drawing}<w:t>three</w:t>{picture.Replace("w:pict", "w:object")}<w:t>four</w:t></w:r></w:p>")
            .Elements.Paragraphs().Runs()
            .Select(_ => _.InlineImageData == null ? _.Text : _.InlineImageUncut ? "VML" : "DrawingML")
            .Where(_ => _.Length > 0)
            .ToList();
        await Assert.That(string.Join(' ', runs)).IsEqualTo("one VML two DrawingML three VML four");
    }

    [Test]
    public async Task One_of_a_link_is_part_of_it()
    {
        var document = PictureFiles.Document(Emf, $"<w:p><w:hyperlink w:anchor=\"here\">{Pict(Shape())}</w:hyperlink></w:p>");
        await Assert.That(Inline(document).HyperlinkUrl).IsEqualTo("#here");
    }

    [Test]
    public async Task One_put_in_as_a_tracked_change_is_marked_as_one()
    {
        var document = PictureFiles.Document(Emf, $"<w:p><w:ins w:id=\"1\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">{Pict(Shape())}{Pict(Group("width:200pt;height:100pt", Member(100, 100, 1000, 600)))}</w:ins></w:p>");
        var pictures = document.Elements.Paragraphs().Runs().Where(_ => _.InlineImageData != null || _.InlineShapeGroup != null).ToList();
        await Assert.That(pictures.Count).IsEqualTo(2);
        await Assert.That(pictures.All(_ => _.Properties.Revision == TrackedRevision.Inserted)).IsTrue();
    }

    [Test]
    public async Task What_is_drawn_elsewhere_is_not_drawn_twice()
    {
        // A DrawingML twin, which is what Word 2010 and later draw
        var twin = PictureFiles.InlineRun().Replace("<w:r>", "").Replace("</w:r>", "");
        var both = PictureFiles.Document(Emf, $"<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"wps\">{twin}</mc:Choice><mc:Fallback><w:pict>{frame}{Shape()}</w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>");
        await Assert.That(Inline(both).InlineImageUncut).IsFalse();

        // A watermark, which the pages of the section draw
        const string placed = "position:absolute;margin-left:0;margin-top:0";
        var marked = PictureFiles.Document(Emf, "<w:p/>", $"<w:p>{Pict(Shape(placed).Replace("id=\"p1\"", "id=\"WordPictureWatermark1\""))}</w:p>");
        await Assert.That(marked.Header!.Elements.OfType<FloatingImageElement>()).IsEmpty();
        var plain = PictureFiles.Document(Emf, "<w:p/>", $"<w:p>{Pict(Shape(placed))}</w:p>");
        await Assert.That(plain.Header!.Elements.OfType<FloatingImageElement>().Count()).IsEqualTo(1);

        // Under a text box of its own, which is filled
        const string box = "<v:textbox><w:txbxContent><w:p><w:r><w:t>over</w:t></w:r></w:p></w:txbxContent></v:textbox>";
        var under = Document(Shape(placed, inside: box)).Elements;
        await Assert.That(under.OfType<FloatingImageElement>()).IsEmpty();
        await Assert.That(under.OfType<FloatingTextBoxElement>().Count()).IsEqualTo(1);
    }

    [Test]
    public async Task A_group_s_pictures_stand_where_the_group_s_text_boxes_do()
    {
        // Such a group is drawn at its paragraph, and takes no room in the line
        const string size = "width:200pt;height:100pt";
        var box = """<v:rect style="position:absolute;left:1100;top:600;width:1000;height:500"><v:textbox><w:txbxContent><w:p><w:r><w:t>beside</w:t></w:r></w:p></w:txbxContent></v:textbox></v:rect>""";
        var elements = Document(Group(size, Member(600, 100, 1000, 600) + box)).Elements;
        var picture = elements.OfType<FloatingImageElement>().Single();
        await Assert.That((picture.HorizontalPositionPoints, picture.VerticalPositionPoints, picture.WidthPoints, picture.HeightPoints)).IsEqualTo((50, 0, 100, 60));
        await Assert.That(elements.OfType<FloatingTextBoxElement>().Single().HorizontalPositionPoints).IsEqualTo(100);
        await Assert.That(elements.Paragraphs().Runs().Any(_ => _.InlineShapeGroup != null)).IsFalse();
    }

    [Test]
    public async Task A_hidden_one_of_a_group_is_drawn_only_in_the_line()
    {
        const string size = "width:200pt;height:100pt";
        var members = Member(100, 100, 1000, 600) + Member(1100, 100, 1000, 600, "visibility:hidden");
        await Assert.That(Document(Group($"position:absolute;{size}", members)).Elements.OfType<FloatingImageElement>().Count()).IsEqualTo(1);
        await Assert.That(Document(Group(size, members)).Elements.Paragraphs().Runs().Single(_ => _.InlineShapeGroup != null).InlineShapeGroup!.Members.Count).IsEqualTo(2);
    }

    [Test]
    public async Task A_turned_group_in_the_line_takes_the_room_of_its_bounds()
    {
        // 200 by 100pt on its side
        var run = Document(Group("width:200pt;height:100pt;rotation:90", Member(100, 100, 2000, 1000))).Elements.Paragraphs().Runs().Single(_ => _.InlineShapeGroup != null);
        var room = run.InlineImageEffectExtent!;
        await Assert.That(200 + room.Left + room.Right).IsEqualTo(100).Within(1e-6);
        await Assert.That(100 + room.Top + room.Bottom).IsEqualTo(200).Within(1e-6);
    }

    [Test]
    public async Task One_in_a_header_or_a_cell_is_drawn()
    {
        (int, int, Rgba32)[] corner = [(22, 22, red), (68, 78, red), (72, 22, blue), (72, 52, white)];
        await AssertPixels(PictureFiles.Document(Emf, "<w:p/>", $"<w:p>{Pict(Shape())}</w:p>"), corner);
        await AssertPixels(
            PictureFiles.Document(
                Emf,
                $"""
                 <w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>
                 <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>{Pict(Shape())}</w:p></w:tc></w:tr></w:tbl><w:p/>
                 """),
            corner);
    }

    [Test]
    [Arguments("width:1e300pt;height:60pt")]
    [Arguments("width:1e30pt;height:1e30pt;rotation:30")]
    [Arguments("width:100pt;height:60pt;rotation:1e300")]
    [Arguments("position:absolute;margin-left:1e300pt;margin-top:-1e300pt;width:1e9pt;height:1e9pt")]
    public async Task One_of_a_size_no_page_has_does_not_fail(string style)
    {
        foreach (var picture in new[] {Emf, Png})
        {
            await Assert.That(PicturePainters.Draw(Document(Shape(size: style), picture)).Count()).IsEqualTo(4);
        }
    }

    [Test]
    // Nothing to draw: no size, no such part, no picture, and a picture that is damaged
    [Arguments("""<v:shape style="width:100pt"><v:imagedata r:id="rIdPicture"/></v:shape>""")]
    [Arguments("""<v:shape style="width:100pt;height:60pt"><v:imagedata r:id="rIdNone"/></v:shape>""")]
    [Arguments("""<v:shape style="width:100pt;height:60pt"/>""")]
    [Arguments("""<v:group style="width:100pt" coordsize="10,10"><v:shape style="width:10;height:10"><v:imagedata r:id="rIdPicture"/></v:shape></v:group>""")]
    [Arguments("""<v:group style="width:100pt;height:60pt" coordsize="0,0"><v:shape style="width:10;height:10"><v:imagedata r:id="rIdPicture"/></v:shape></v:group>""")]
    [Arguments("""<v:shape style="width:NaNpt;height:60pt"><v:imagedata r:id="rIdPicture"/></v:shape>""")]
    [Arguments("""<v:shape style="width:Infinitypt;height:60pt"><v:imagedata r:id="rIdPicture"/></v:shape>""")]
    [Arguments("""<v:group style="width:100pt;height:60pt" coordsize="10,10"><v:shape style="width:NaN;height:10"><v:imagedata r:id="rIdPicture"/></v:shape></v:group>""")]
    [Arguments("""<v:group style="width:100pt;height:60pt" coordsize="10,10"><v:shape style="width:Infinity;height:10"><v:imagedata r:id="rIdPicture"/></v:shape></v:group>""")]
    [Arguments("""<v:group style="width:100pt;height:60pt" coordsize="1e-300,10"><v:shape style="width:10;height:10"><v:imagedata r:id="rIdPicture"/></v:shape></v:group>""")]
    [Arguments("""<v:group style="width:100pt;height:60pt" coordsize="10,10"><v:shape style="left:1e300;width:10;height:10"><v:imagedata r:id="rIdPicture"/></v:shape></v:group>""")]
    public async Task One_with_nothing_to_draw_is_passed_over(string shape) =>
        await Assert.That(Document(shape).Elements.Paragraphs().Runs().Any(_ => _.InlineImageData != null || _.InlineShapeGroup != null)).IsFalse();
}
