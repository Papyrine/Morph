using TUnit.Assertions.Enums;

/// <summary>
/// The clips of a metafile, against what Word 16 (its PDF and its XPS) and PowerPoint 16 (its slides) drew of
/// the same records in a picture of 1000 by 1000 device units, 2026-12-24. Each case is drawn in red, and its
/// numbers are the box the red stood in and how many of the million units were red in Word; PowerPoint's differ
/// by the odd row at an edge, and SetMetaRgn it does not pass over.
/// </summary>
public class MetafileClipTests
{
    const int red = 0x0000FF;
    const int blue = 0xFF0000;

    // SelectClipPath's and ExtSelectClipRgn's modes.
    const int and = 1;
    const int or = 2;
    const int xor = 3;
    const int diff = 4;
    const int copy = 5;

    static readonly (int Left, int Top, int Right, int Bottom) first = (200, 200, 600, 600);
    static readonly (int Left, int Top, int Right, int Bottom) second = (400, 400, 800, 800);

    [Test]
    [Arguments("intersect", 200, 300, 700, 600, 149700)]
    [Arguments("intersect twice", 400, 400, 600, 600, 40397)]
    [Arguments("exclude", 100, 100, 900, 900, 519100)]
    [Arguments("intersect and exclude", 200, 200, 600, 600, 119998)]
    [Arguments("offset", 350, 450, 650, 750, 90298)]
    [Arguments("offset in a window of 500", 300, 400, 500, 600, 40198)]
    [Arguments("offset past what is drawn", 500, 200, 900, 600, 159999)]
    [Arguments("offset of nothing", 100, 100, 900, 900, 638401)]
    [Arguments("region of two", 100, 100, 900, 800, 219999)]
    [Arguments("region in a window of 500", 100, 100, 400, 300, 60000)]
    [Arguments("region of none", 0, 0, 0, 0, 0)]
    [Arguments("region and", 400, 400, 600, 600, 40397)]
    [Arguments("region or", 200, 200, 800, 800, 279599)]
    [Arguments("region xor", 200, 200, 800, 800, 239998)]
    [Arguments("region diff", 200, 200, 600, 600, 119998)]
    [Arguments("region copy", 400, 400, 800, 800, 160801)]
    [Arguments("region given up", 100, 100, 900, 900, 638401)]
    [Arguments("region of no data and", 200, 200, 600, 600, 159999)]
    [Arguments("or with no clip", 100, 100, 900, 900, 638401)]
    [Arguments("xor with no clip", 100, 100, 900, 900, 479200)]
    [Arguments("diff with no clip", 100, 100, 900, 900, 479200)]
    [Arguments("path and", 238, 200, 600, 600, 94300)]
    [Arguments("path or", 150, 150, 850, 750, 275299)]
    [Arguments("path xor", 150, 150, 850, 750, 181809)]
    [Arguments("path diff", 200, 200, 600, 600, 65870)]
    [Arguments("path copy", 150, 150, 850, 750, 209601)]
    [Arguments("path left open", 150, 150, 850, 750, 209601)]
    [Arguments("path never made", 100, 100, 900, 900, 638401)]
    [Arguments("path with nothing in it", 100, 100, 900, 900, 638401)]
    [Arguments("path of a line", 0, 0, 0, 0, 0)]
    [Arguments("path not ended", 0, 0, 0, 0, 0)]
    [Arguments("star alternate", 120, 100, 880, 824, 124754)]
    [Arguments("star winding", 120, 100, 880, 824, 179964)]
    [Arguments("curved path", 500, 100, 875, 900, 240063)]
    [Arguments("turned intersect", 273, 273, 720, 647, 80023)]
    [Arguments("turned exclude", 100, 100, 900, 900, 559000)]
    [Arguments("turned offset", 373, 300, 773, 700, 160801)]
    [Arguments("turned region", 200, 200, 600, 600, 159999)]
    [Arguments("turned and straight", 300, 300, 600, 635, 62401)]
    [Arguments("exclude in a window of 500", 100, 100, 900, 900, 598601)]
    [Arguments("exclude the other way round", 100, 100, 900, 900, 519100)]
    [Arguments("intersect of no width", 200, 200, 600, 600, 159999)]
    [Arguments("intersect the other way round", 0, 0, 1000, 1000, 998001)]
    [Arguments("intersect up a page", 200, 200, 600, 500, 119999)]
    [Arguments("two apart", 0, 0, 0, 0, 0)]
    [Arguments("two apart or a third", 400, 400, 800, 800, 160801)]
    [Arguments("SetMetaRgn", 400, 400, 800, 800, 160801)]
    [Arguments("outside the frame", 0, 300, 500, 1000, 350000)]
    public async Task An_emf_is_clipped_as_Office_clips_it(string name, int left, int top, int right, int bottom, int ink)
    {
        var drawing = MetafileReader.Read(Emf(name));
        var (box, drawn) = Ink(drawing);
        await AssertBox(box, (left, top, right, bottom));
        await Assert.That(drawn).IsEqualTo(ink).Within(3000);
    }

    // A corner's tip is less than a unit wide, and Word's own is a unit off at some edges.
    static async Task AssertBox((int Left, int Top, int Right, int Bottom) actual, (int Left, int Top, int Right, int Bottom) expected)
    {
        await Assert.That(actual.Left).IsEqualTo(expected.Left).Within(2);
        await Assert.That(actual.Top).IsEqualTo(expected.Top).Within(2);
        await Assert.That(actual.Right).IsEqualTo(expected.Right).Within(2);
        await Assert.That(actual.Bottom).IsEqualTo(expected.Bottom).Within(2);
    }

    static byte[] Emf(string name)
    {
        var emf = new EmfBuilder().Fill(red);
        switch (name)
        {
            case "intersect":
                return emf.Record(30, 200, 300, 700, 600).Rectangle(0, 0, 1000, 1000).Build();
            case "intersect twice":
                return Intersect(emf, first).Record(30, 400, 400, 800, 800).Rectangle(0, 0, 1000, 1000).Build();
            case "exclude":
                return emf.Record(29, 300, 300, 600, 700).Rectangle(100, 100, 900, 900).Build();
            case "intersect and exclude":
                return Intersect(emf, first).Record(29, 400, 400, 800, 800).Rectangle(0, 0, 1000, 1000).Build();
            case "offset":
                return emf.Record(30, 200, 200, 500, 500).Record(26, 150, 250).Rectangle(0, 0, 1000, 1000).Build();
            case "offset in a window of 500":
                return Window(emf, 500).Record(30, 100, 100, 200, 200).Record(26, 50, 100).Rectangle(0, 0, 500, 500).Build();
            case "offset past what is drawn":
                return Intersect(emf, first).Record(26, 300, 0).Rectangle(100, 100, 900, 900).Build();
            case "offset of nothing":
                return emf.Record(26, 300, 300).Rectangle(100, 100, 900, 900).Build();
            case "region of two":
                return Region(emf, copy, (100, 100, 400, 300), (500, 400, 900, 800)).Rectangle(0, 0, 1000, 1000).Build();
            case "region in a window of 500":
                return Region(Window(emf, 500), copy, (100, 100, 400, 300)).Rectangle(0, 0, 500, 500).Build();
            case "region of none":
                return Region(emf, copy).Rectangle(0, 0, 1000, 1000).Build();
            case "region and" or "region or" or "region xor" or "region diff" or "region copy":
                return Region(Intersect(emf, first), Mode(name), second).Rectangle(0, 0, 1000, 1000).Build();
            case "region given up":
                return Intersect(emf, first).Record(75, 0, copy).Rectangle(100, 100, 900, 900).Build();
            case "region of no data and":
                return Intersect(emf, first).Record(75, 0, and).Rectangle(0, 0, 1000, 1000).Build();
            case "or with no clip" or "xor with no clip" or "diff with no clip":
                return Region(emf, Mode($"region {name.Split(' ')[0]}"), second).Rectangle(100, 100, 900, 900).Build();
            case "path and" or "path or" or "path xor" or "path diff" or "path copy":
                return Triangle(Intersect(emf, first)).Record(61).Record(60).Record(67, Mode(name)).Rectangle(0, 0, 1000, 1000).Build();
            case "path left open":
                return Triangle(emf).Record(60).Record(67, copy).Rectangle(0, 0, 1000, 1000).Build();
            case "path never made":
                return emf.Record(67, copy).Rectangle(100, 100, 900, 900).Build();
            case "path with nothing in it":
                return emf.Record(59).Record(60).Record(67, copy).Rectangle(100, 100, 900, 900).Build();
            case "path of a line":
                return emf.Record(59).Record(27, 100, 100).Record(54, 800, 800).Record(60).Record(67, copy).Rectangle(0, 0, 1000, 1000).Build();
            case "path not ended":
                return Triangle(emf).Record(61).Record(67, copy).Rectangle(0, 0, 1000, 1000).Build();
            case "star alternate" or "star winding":
                emf.Record(19, name == "star winding" ? 2 : 1).Record(59).Record(27, 500, 100);
                foreach (var (x, y) in new[] {(735, 824), (120, 376), (880, 376), (265, 824)})
                {
                    emf.Record(54, x, y);
                }

                return emf.Record(61).Record(60).Record(67, copy).Rectangle(0, 0, 1000, 1000).Build();
            case "curved path":
                return emf.Record(59).Record(27, 500, 100).Record(5, 0, 0, 999, 999, 3, 1000, 100, 1000, 900, 500, 900).Record(61).Record(60).Record(67, copy).Rectangle(0, 0, 1000, 1000).Build();
            case "turned intersect":
                return Upright(Turned(emf).Record(30, 200, 200, 600, 400)).Rectangle(0, 0, 1000, 1000).Build();
            case "turned exclude":
                return Upright(Turned(emf).Record(29, 200, 200, 600, 400)).Rectangle(100, 100, 900, 900).Build();
            case "turned offset":
                return Upright(Turned(Intersect(emf, first)).Record(26, 200, 0)).Rectangle(0, 0, 1000, 1000).Build();
            case "turned region":
                return Upright(Region(Turned(emf), copy, first)).Rectangle(0, 0, 1000, 1000).Build();
            case "turned and straight":
                return Upright(Turned(emf).Record(30, 200, 200, 600, 400)).Record(30, 300, 300, 600, 700).Rectangle(0, 0, 1000, 1000).Build();
            case "exclude in a window of 500":
                return Window(emf, 500).Record(29, 100, 100, 300, 300).Rectangle(50, 50, 450, 450).Build();
            case "exclude the other way round":
                return emf.Record(29, 600, 700, 300, 300).Rectangle(100, 100, 900, 900).Build();
            case "intersect of no width":
                return Intersect(emf, first).Record(30, 300, 300, 300, 300).Rectangle(0, 0, 1000, 1000).Build();
            case "intersect the other way round":
                return emf.Record(30, 700, 600, 200, 300).Rectangle(0, 0, 1000, 1000).Build();
            case "intersect up a page":
                return emf.Record(17, 8).Record(9, 1000, -1000).Record(11, 1000, 1000).Record(30, 200, -500, 600, -200).Rectangle(0, 0, 1000, -1000).Build();
            case "two apart":
                return emf.Record(30, 100, 100, 300, 300).Record(30, 500, 500, 700, 700).Rectangle(0, 0, 1000, 1000).Build();
            case "two apart or a third":
                return Region(emf.Record(30, 100, 100, 300, 300).Record(30, 500, 500, 700, 700), or, second).Rectangle(0, 0, 1000, 1000).Build();
            case "SetMetaRgn":
                return Region(Intersect(emf, first).Record(28), copy, second).Rectangle(0, 0, 1000, 1000).Build();
            case "outside the frame":
                return emf.Rectangle(-300, 300, 500, 1300).Build();
            default:
                throw new ArgumentOutOfRangeException(nameof(name), name, null);
        }
    }

    // A WMF's regions, and what it excludes, are in the pixels of the screen Office runs on, at the picture's
    // own size: 1000 units of 240 to the inch, which came out 2.198 units to a pixel where the screen's own
    // width gives it 109.2 to the inch, and is 2.5 for the 96 taken here.
    [Test]
    [Arguments("intersect", 200, 300, 700, 600, 150000)]
    [Arguments("offset", 350, 450, 650, 750, 90000)]
    [Arguments("window set after", 200, 200, 600, 600, 160000)]
    [Arguments("region", 750, 500, 1000, 1000, 125000)]
    [Arguments("region in a window of 500", 750, 500, 1000, 1000, 125000)]
    [Arguments("region of two scans", 250, 500, 1000, 1000, 187500)]
    [Arguments("region and intersect", 750, 600, 900, 1000, 60000)]
    [Arguments("exclude", 100, 100, 900, 900, 632500)]
    [Arguments("outside the box", 0, 300, 500, 1000, 350000)]
    [Arguments("slot of a brush", 100, 100, 900, 900, 640000)]
    public async Task A_wmf_is_clipped_as_Office_clips_it(string name, int left, int top, int right, int bottom, int ink)
    {
        var (box, drawn) = Ink(MetafileReader.Read(Wmf(name).Build((0, 0, 1000, 1000), 240)));
        await Assert.That(box).IsEqualTo((left, top, right, bottom));
        await Assert.That(drawn).IsEqualTo(ink).Within(2000);
    }

    static WmfBuilder Wmf(string name)
    {
        var wmf = new WmfBuilder().Window(0, 0, 1000, 1000).RedFill();

        // One scan: from 200 to 700 down, and from 300 to 800 across.
        int[] scan = [2, 200, 700, 300, 800, 2];
        return name switch
        {
            "intersect" => wmf.Record(0x0416, 600, 700, 300, 200).Rectangle(0, 0, 1000, 1000),
            "offset" => wmf.Record(0x0416, 500, 500, 200, 200).Record(0x0220, 250, 150).Rectangle(0, 0, 1000, 1000),
            "window set after" => wmf.Record(0x0416, 600, 600, 200, 200).Window(0, 0, 2000, 2000).Rectangle(0, 0, 2000, 2000),
            "region" => wmf.Record(0x06FF, [0, 6, 0, 0, 34, 1, 2, 300, 200, 800, 700, .. scan]).Record(0x012C, 2).Rectangle(0, 0, 1000, 1000),
            "region in a window of 500" => wmf.Window(0, 0, 500, 500).Record(0x06FF, [0, 6, 0, 0, 34, 1, 2, 300, 200, 800, 700, .. scan]).Record(0x012C, 2).Rectangle(0, 0, 500, 500),
            "region of two scans" => wmf.Record(0x06FF, [0, 6, 0, 0, 54, 2, 4, 100, 200, 900, 700, 4, 200, 300, 100, 200, 250, 350, 4, .. new[] {2, 300, 700, 300, 800, 2}]).Record(0x012C, 2).Rectangle(0, 0, 1000, 1000),
            "region and intersect" => wmf.Record(0x06FF, [0, 6, 0, 0, 34, 1, 2, 300, 200, 800, 700, .. scan]).Record(0x012C, 2).Record(0x0416, 1000, 900, 600, 0).Rectangle(0, 0, 1000, 1000),
            "exclude" => wmf.Record(0x0415, 100, 100, 70, 60).Rectangle(100, 100, 900, 900),
            "outside the box" => wmf.Rectangle(-300, 300, 500, 1300),
            "slot of a brush" => wmf.Record(0x012C, 1).Rectangle(100, 100, 900, 900),
            _ => throw new ArgumentOutOfRangeException(nameof(name), name, null)
        };
    }

    // Without the header that says how many units there are to the inch, a pixel is a unit.
    [Test]
    public async Task A_wmf_with_no_header_has_its_regions_in_units()
    {
        var (box, _) = Ink(MetafileReader.Read(Wmf("region").Build()));
        await Assert.That(box).IsEqualTo((300, 200, 800, 700));
    }

    // SaveDC keeps the clip with the rest and RestoreDC brings it back, so what is drawn after stands whole.
    [Test]
    public async Task A_clip_is_saved_and_restored()
    {
        var drawing = MetafileReader.Read(
            Intersect(new EmfBuilder().Record(30, 100, 100, 900, 900).Record(33), first)
                .Fill(red)
                .Rectangle(0, 0, 1000, 1000)
                .Record(34, -1)
                .Fill(blue)
                .Rectangle(700, 0, 1000, 1000)
                .Build())!;

        await Assert.That(drawing.Items.Cast<MetafilePath>().Select(_ => _.FillHex!)).IsEquivalentTo(["FF0000", "0000FF"]);
        await Assert.That(Ink(new([drawing.Items[0]])).Box).IsEqualTo((200, 200, 600, 600));
        await Assert.That(Ink(new([drawing.Items[1]])).Box).IsEqualTo((700, 100, 900, 900));
    }

    // Records inside a path's bracket are played as ever, so a clip set there holds for the path when it is
    // filled; and the path a clip has used is not there to be filled.
    [Test]
    public async Task A_clip_and_a_path_do_not_wait_for_each_other()
    {
        var clipped = MetafileReader.Read(
            new EmfBuilder().Fill(red)
                .Record(59).Record(27, 500, 150)
                .Record(30, 200, 200, 600, 600)
                .Record(54, 850, 750).Record(54, 150, 750)
                .Record(61).Record(60).Record(62, 0, 0, 999, 999)
                .Build());
        var (box, ink) = Ink(clipped);
        await AssertBox(box, (238, 200, 600, 600));
        await Assert.That(ink).IsEqualTo(94309).Within(2000);

        await Assert.That(MetafileReader.Read(Triangle(new EmfBuilder().Fill(red)).Record(61).Record(60).Record(67, copy).Record(62, 0, 0, 999, 999).Build())).IsNull();
    }

    // ETO_CLIPPED cuts a text to the rectangle its record holds, in an EMF and in a WMF; the same rectangle
    // without it cuts nothing.
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task A_text_is_cut_to_its_own_rectangle(bool cut)
    {
        int[] rectangle = [200, 430, 700, 520];
        var emf = MetafileReader.Read(
            new EmfBuilder()
                .Record(84, [0, 0, 999, 999, 2, 0, 0, 150, 400, 2, 76, cut ? 4 : 0, .. rectangle, 0, 'A' | 'B' << 16])
                .Build())!;
        var wmf = MetafileReader.Read(
            new WmfBuilder().Window(0, 0, 1000, 1000)
                .Record(0x0A32, [400, 150, 2, cut ? 4 : 0, .. cut ? rectangle : [], 'A' | 'B' << 8])
                .Build())!;
        foreach (var drawing in new[] {emf, wmf})
        {
            var text = (MetafileText) drawing.Items.Single();
            await Assert.That(text.Text).IsEqualTo("AB");
            if (!cut)
            {
                await Assert.That(text.Clip).IsNull();
                continue;
            }

            await Assert.That(text.Clip!.Figures).IsNull();
            await Assert.That((text.Clip.Left, text.Clip.Top, text.Clip.Right, text.Clip.Bottom)).IsEqualTo((0.2, 0.43, 0.7, 0.52));
        }
    }

    // What lies wholly inside its clip is drawn with none, so a chart whose plot is clipped to a box around it
    // stays the shapes and text it was; and what is wholly outside is left out.
    [Test]
    public async Task What_a_clip_does_not_cut_is_drawn_without_it()
    {
        var drawing = MetafileReader.Read(
            Intersect(new EmfBuilder().Fill(red), first)
                .Rectangle(250, 250, 500, 500)
                .Rectangle(700, 700, 800, 800)
                .Rectangle(100, 250, 500, 500)
                .Record(38, 5, 0, 1, 0, blue)
                .Record(37, 5)
                .Record(34, -1)
                .Record(75, 0, copy)
                .Rectangle(0, 0, 1000, 1000)
                .Build())!;

        await Assert.That(drawing.Items.Select(_ => _.Clip != null)).IsEquivalentTo([false, true, false]);
        await Assert.That(drawing.Parts().Count()).IsEqualTo(3);
    }

    // Office shows nothing of a picture past its frame, a WMF's box as an EMF's rclFrame. What only reaches a
    // hair over, as the edge of a rule along the frame does, is left as it was.
    [Test]
    public async Task What_runs_out_of_the_frame_is_cut_at_it()
    {
        var emf = new EmfBuilder().Fill(red);
        var wmf = new WmfBuilder().Window(0, 0, 1000, 1000).RedFill();
        (int Left, int Top, int Right, int Bottom)[] boxes = [(-1, 200, 1001, 400), (600, 200, 1200, 400), (1100, 200, 1200, 400)];
        foreach (var (left, top, right, bottom) in boxes)
        {
            emf.Rectangle(left, top, right, bottom);
            wmf.Rectangle(left, top, right, bottom);
        }

        foreach (var drawing in new[] {MetafileReader.Read(emf.Build())!, MetafileReader.Read(wmf.Build((0, 0, 1000, 1000), 96))!})
        {
            await Assert.That(drawing.Items.Select(_ => _.Clip)).IsEquivalentTo([null, new MetafileClip(0, 0, 1, 1, null)], CollectionOrdering.Matching);
        }
    }

    [Test]
    public async Task Every_painter_clips()
    {
        // The star in the page's 300 points square, a point to a third of a hundredth of the frame: red in its
        // arms, white in the pentagon in the middle and outside.
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Picture(Emf("star alternate")))))
        {
            await Assert.That(page[150, 50]).IsEqualTo(new Rgba32(255, 0, 0)).Because(painter);
            await Assert.That(page[60, 120]).IsEqualTo(new Rgba32(255, 0, 0)).Because(painter);
            await Assert.That(page[150, 150]).IsEqualTo(new Rgba32(255, 255, 255)).Because(painter);
            await Assert.That(page[60, 60]).IsEqualTo(new Rgba32(255, 255, 255)).Because(painter);
        }

        // The turned box, whose lower left corner is at (273, 446) of the frame's thousandths.
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document(Picture(Emf("turned intersect")))))
        {
            await Assert.That(page[150, 138]).IsEqualTo(new Rgba32(255, 0, 0)).Because(painter);
            await Assert.That(page[90, 160]).IsEqualTo(new Rgba32(255, 255, 255)).Because(painter);
            await Assert.That(page[200, 100]).IsEqualTo(new Rgba32(255, 255, 255)).Because(painter);
        }
    }

    [Test]
    public async Task The_html_clips_its_svg()
    {
        var html = HtmlExporter.Export(PicturePainters.Document(Picture(Emf("path and"))), new() {EmitDocument = false});
        var svg = Encoding.UTF8.GetString(Convert.FromBase64String(Regex.Match(html, "data:image/svg\\+xml;base64,([^\"]*)").Groups[1].Value));
        await Assert.That(svg).Contains("<clipPath id=\"c1\">").And.Contains("<g clip-path=\"url(#c1)\">");
        await Assert.That(XDocument.Parse(svg).Root!.Elements().Count()).IsEqualTo(2);
    }

    // On a slide what is not clipped is still shapes and text of the page's own, and what is clipped a picture
    // of the same drawing, in its place among them.
    [Test]
    public async Task A_slide_has_the_clipped_part_of_a_preview_as_a_picture()
    {
        var emf = Intersect(
                new EmfBuilder().Fill(red).Rectangle(0, 0, 100, 100).Record(33),
                first)
            .Rectangle(100, 250, 500, 500)
            .Record(34, -1)
            .Rectangle(800, 800, 900, 900)
            .Build();
        var elements = PictureFiles.SlideObject(emf);

        await Assert.That(elements.Select(_ => _.GetType())).IsEquivalentTo([typeof(FloatingShapeElement), typeof(FloatingImageElement), typeof(FloatingShapeElement)], CollectionOrdering.Matching);
        var picture = (FloatingImageElement) elements[1];
        await Assert.That(picture.Metafile!.Items).Count().IsEqualTo(1);
        await Assert.That((picture.WidthPoints, picture.HeightPoints)).IsEqualTo((200d, 200d));
        await Assert.That(Encoding.UTF8.GetString(picture.ImageData)).Contains("clip-path");
        foreach (var (painter, page) in PicturePainters.Draw(PicturePainters.Document([.. elements])))
        {
            // The page's margin is 20 points, which a slide's is not.
            await Assert.That(page[80, 90]).IsEqualTo(new Rgba32(255, 0, 0)).Because(painter);
            await Assert.That(page[30, 90]).IsEqualTo(new Rgba32(255, 255, 255)).Because(painter);
            await Assert.That(page[170, 190]).IsEqualTo(new Rgba32(255, 0, 0)).Because(painter);
        }
    }

    // Everything a file can ask of a clip is bounded: one that would take more than a few million steps to
    // work out is passed over, and the drawing goes on.
    [Test]
    public async Task Clips_that_take_too_long_are_passed_over()
    {
        // A comb of 4,000 slanted teeth, crossed with itself lying the other way.
        var emf = new EmfBuilder().Fill(red).Record(59);
        for (var tooth = 0; tooth < 4000; tooth++)
        {
            emf.Record(27, tooth, 0).Record(54, tooth * 7 % 1000, 1000).Record(54, tooth * 7 % 1000 + 1, 1000).Record(61);
        }

        emf.Record(60).Record(67, copy);

        // And a region of many rectangles, taken away again and again.
        var strips = Enumerable.Range(0, 5000).Select(_ => (_ % 100 * 10, _ / 100 * 20, _ % 100 * 10 + 5, _ / 100 * 20 + 10)).ToArray();
        for (var time = 0; time < 200; time++)
        {
            Region(emf, time % 2 == 0 ? xor : diff, strips).Record(26, 1, 1);
        }

        var data = emf.Rectangle(0, 0, 1000, 1000).Build();
        var watch = Stopwatch.StartNew();
        await Assert.That(MetafileReader.Read(data)!.Items).Count().IsEqualTo(1);
        await Assert.That(watch.Elapsed).IsLessThan(TimeSpan.FromSeconds(20));
    }

    static FloatingImageElement Picture(byte[] emf) =>
        new()
        {
            ImageData = emf,
            ContentType = "image/x-emf",
            Metafile = MetafileReader.Read(emf),
            WidthPoints = 300,
            HeightPoints = 300,
            HorizontalAnchor = HorizontalAnchor.Page,
            VerticalAnchor = VerticalAnchor.Page
        };

    static int Mode(string name) =>
        name.Split(' ')[1] switch
        {
            "and" => and,
            "or" => or,
            "xor" => xor,
            "diff" => diff,
            _ => copy
        };

    static EmfBuilder Intersect(EmfBuilder emf, (int Left, int Top, int Right, int Bottom) box) =>
        emf.Record(30, box.Left, box.Top, box.Right, box.Bottom);

    // Its world transform is taken away again by Upright.
    static EmfBuilder Turned(EmfBuilder emf) =>
        World(emf, 0.8660254f, 0.5f, -0.5f, 0.8660254f, 300);

    static EmfBuilder Upright(EmfBuilder emf) =>
        World(emf, 1, 0, 0, 1, 0);

    static EmfBuilder World(EmfBuilder emf, params float[] values) =>
        emf.Record(35, [.. values.Append(0).Select(BitConverter.SingleToInt32Bits)]);

    static EmfBuilder Window(EmfBuilder emf, int extent) =>
        emf.Record(17, 8).Record(9, extent, extent).Record(11, 1000, 1000);

    static EmfBuilder Triangle(EmfBuilder emf) =>
        emf.Record(59).Record(27, 500, 150).Record(54, 850, 750).Record(54, 150, 750);

    static EmfBuilder Region(EmfBuilder emf, int mode, params (int Left, int Top, int Right, int Bottom)[] boxes) =>
        emf.Record(75, [32 + boxes.Length * 16, mode, 32, 1, boxes.Length, boxes.Length * 16, 0, 0, 0, 0, .. boxes.SelectMany(_ => new[] {_.Left, _.Top, _.Right, _.Bottom})]);

    // The box a drawing's fills stand in and how much of the frame they cover, in thousandths and millionths of
    // it, looked for at the middle of each unit.
    static ((int Left, int Top, int Right, int Bottom) Box, int Ink) Ink(MetafileDrawing? drawing)
    {
        var covered = 0;
        var (left, top, right, bottom) = (1000, 1000, 0, 0);
        for (var y = 0; y < 1000 && drawing != null; y++)
        {
            for (var x = 0; x < 1000; x++)
            {
                var (across, down) = ((x + 0.5) / 1000, (y + 0.5) / 1000);
                if (!drawing.Items.Cast<MetafilePath>().Any(_ => Covers(_, across, down)))
                {
                    continue;
                }

                covered++;
                (left, top, right, bottom) = (Math.Min(left, x), Math.Min(top, y), Math.Max(right, x + 1), Math.Max(bottom, y + 1));
            }
        }

        return (covered == 0 ? (0, 0, 0, 0) : (left, top, right, bottom), covered);
    }

    static bool Covers(MetafilePath path, double x, double y) =>
        (path.Clip == null || (path.Clip.Left <= x && x < path.Clip.Right && path.Clip.Top <= y && y < path.Clip.Bottom && (path.Clip.Figures == null || Winding(path.Clip.Figures, x, y) != 0))) &&
        (path.EvenOdd ? Winding(path.Figures, x, y) % 2 != 0 : Winding(path.Figures, x, y) != 0);

    // How many times round a point the figures go.
    static int Winding(IReadOnlyList<IReadOnlyList<(double X, double Y)>> figures, double x, double y)
    {
        var winding = 0;
        foreach (var figure in figures)
        {
            for (var index = 0; index < figure.Count; index++)
            {
                var from = figure[index];
                var to = figure[(index + 1) % figure.Count];
                if (from.Y <= y != to.Y <= y &&
                    from.X + (to.X - from.X) * (y - from.Y) / (to.Y - from.Y) < x)
                {
                    winding += from.Y < to.Y ? 1 : -1;
                }
            }
        }

        return winding;
    }
}
