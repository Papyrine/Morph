using TUnit.Assertions.Enums;

/// <summary>
/// The rules <see cref="MetafileReader"/> plays a metafile by, each checked against how Windows plays the
/// same bytes (GDI+ through <c>Graphics.DrawImage</c>, and <c>PlayEnhMetaFile</c> for an EMF, 2026-12-24).
/// The files are built here, one rule each.
/// </summary>
public class MetafilePlaybackTests
{
    const int red = 0x0000FF;

    static List<MetafilePath> Paths(byte[] data) =>
        [.. MetafileReader.Read(data)!.Items.Cast<MetafilePath>()];

    // The box a path's points lie in, in thousandths of the frame.
    static (double Left, double Top, double Right, double Bottom) Box(MetafilePath path)
    {
        var points = path.Figures.SelectMany(_ => _).ToList();
        return (
            Math.Round(points.Min(_ => _.X) * 1000),
            Math.Round(points.Min(_ => _.Y) * 1000),
            Math.Round(points.Max(_ => _.X) * 1000),
            Math.Round(points.Max(_ => _.Y) * 1000));
    }

    static (double Left, double Top, double Right, double Bottom) OnlyBox(byte[] data) =>
        Box(Paths(data).Single());

    // A polygon, a poly-polygon and a text that claim 2 billion points or characters. GDI and GDI+ stop at
    // such a record and keep what was drawn before it. A rectangle with half its corners they read on past, into
    // the next record, and play the rest; here it ends the drawing like the others.
    [Test]
    [Arguments(3, new[] {0, 0, 10, 10, 0x7FFFFFFF, 1, 1, 9, 9})]
    [Arguments(3, new[] {0, 0, 10, 10, -1, 1, 1, 9, 9})]
    [Arguments(86, new[] {0, 0, 10, 10, 1000, 1, 1, 9, 9})]
    [Arguments(2, new[] {0, 0, 10, 10, 0x7FFFFFFF, 1, 1, 9, 9})]
    [Arguments(6, new[] {0, 0, 10, 10, 0x7FFFFFFF, 1, 1, 9, 9})]
    [Arguments(8, new[] {0, 0, 10, 10, 0x7FFFFFFF, 8, 4, 4})]
    [Arguments(8, new[] {0, 0, 10, 10, 2, 8, 0x7FFFFFFF, 4, 1, 1, 9, 9})]
    [Arguments(84, new[] {0, 0, 10, 10, 1, 0, 0, 100, 100, 0x7FFFFFFF, 0x7FFFFFFF, 0, 0, 0, 0, 0, 0})]
    [Arguments(43, new[] {1, 1})]
    public async Task An_emf_record_that_claims_more_than_it_holds_ends_the_drawing(int type, int[] values)
    {
        var data = new EmfBuilder()
            .Fill(red)
            .Rectangle(0, 0, 500, 500)
            .Record((uint) type, values)
            .Rectangle(500, 500, 1000, 1000)
            .Build();

        await Assert.That(OnlyBox(data)).IsEqualTo((0, 0, 500, 500));
    }

    // The whole of a 168-byte file that made a conversion throw OutOfMemoryException.
    [Test]
    public async Task An_emf_of_nothing_but_a_damaged_record_is_no_drawing()
    {
        var data = new EmfBuilder()
            .Record(8, 0, 0, 10, 10, 0x7FFFFFFF, 8, 4, 4)
            .Build();

        await Assert.That(data.Length).IsEqualTo(168);
        await Assert.That(MetafileReader.Read(data)).IsNull();
        await Assert.That(MetafileSvg.Write(data, 100, 100)).IsNull();
    }

    // GDI+ passes over a WMF's damaged record and plays the rest.
    [Test]
    [Arguments(0x0538, new[] {2000, 4, 1, 1, 2, 2})]
    [Arguments(0x0538, new[] {2, 4, 4, 1, 1, 2, 2})]
    [Arguments(0x0324, new[] {32000, 1, 1, 2, 2})]
    [Arguments(0x0325, new[] {-4, 1, 1, 2, 2})]
    [Arguments(0x041B, new[] {32000})]
    [Arguments(0x0521, new[] {32000, 0x4141})]
    [Arguments(0x0A32, new[] {0, 0, 32000, 0, 0x4141})]
    [Arguments(0x020C, new int[0])]
    public async Task A_wmf_record_that_claims_more_than_it_holds_is_passed_over(int function, int[] words)
    {
        var data = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .RedFill()
            .Rectangle(0, 0, 500, 500)
            .Record((ushort) function, words)
            .Rectangle(500, 500, 1000, 1000)
            .Build((0, 0, 1000, 1000));

        var boxes = Paths(data).ConvertAll(Box);
        await Assert.That(boxes).IsEquivalentTo([(0d, 0d, 500d, 500d), (500d, 500d, 1000d, 1000d)], CollectionOrdering.Matching);
    }

    // A record whose size in bytes wraps past an int once sent the reader back over the records before it,
    // for ever. GDI+ ends there, as at any record longer than the file.
    [Test]
    [Arguments(0x7FFFFFFF)]
    [Arguments(0x7FFFFFF9)]
    [Arguments(0x40000003)]
    [Arguments(-1)]
    public async Task A_wmf_record_longer_than_the_file_ends_the_drawing(int words)
    {
        var data = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .RedFill()
            .Rectangle(0, 0, 500, 500)
            .Rectangle(500, 500, 1000, 1000)
            .Build((0, 0, 1000, 1000));
        // The second rectangle's record, 7 words of it, stands before the 3 words that end the file.
        BitConverter.GetBytes(words).CopyTo(data, data.Length - 20);

        await Assert.That(OnlyBox(data)).IsEqualTo((0, 0, 500, 500));
    }

    // A world transform is four floats of the file's own, and one that is infinite, or no number, or takes a
    // point past where GDI draws made a PDF conversion throw. What it carries off is not drawn.
    [Test]
    [Arguments(float.PositiveInfinity)]
    [Arguments(float.NaN)]
    [Arguments(float.MaxValue)]
    [Arguments(-1e9f)]
    public async Task What_a_transform_carries_out_of_reach_is_not_drawn(float scale)
    {
        var data = new EmfBuilder()
            .Fill(red)
            .Rectangle(0, 0, 500, 500)
            .Record(35, BitConverter.SingleToInt32Bits(scale), 0, 0, BitConverter.SingleToInt32Bits(scale), 0, 0)
            .Rectangle(100, 100, 200, 200)
            .Record(84, 0, 0, 10, 10, 1, 0, 0, 100, 100, 2, 76, 0, 0, 0, 0, 0, 0, 'A' | 'B' << 16)
            .Build();

        await Assert.That(OnlyBox(data)).IsEqualTo((0, 0, 500, 500));
    }

    // The objects a WMF makes take the lowest slot free, and a slot freed is the next one taken.
    [Test]
    public async Task A_wmf_object_takes_the_lowest_free_slot()
    {
        var data = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .RedFill()
            .Record(0x02FC, 0, 0x1111, 0, 0)
            .Record(0x02FC, 0, 0x2222, 0, 0)
            .Record(0x02FC, 0, 0x3333, 0, 0)
            // Slots 3 and 2 freed, the later one twice, then two brushes made: 2, then 3, then 5.
            .Record(0x01F0, 3)
            .Record(0x01F0, 2)
            .Record(0x01F0, 2)
            .Record(0x02FC, 0, 0x4444, 0, 0)
            .Record(0x02FC, 0, 0x5555, 0, 0)
            .Record(0x02FC, 0, 0x6666, 0, 0)
            .Record(0x012D, 2)
            .Rectangle(0, 0, 100, 100)
            .Record(0x012D, 3)
            .Rectangle(0, 0, 100, 100)
            .Record(0x012D, 5)
            .Rectangle(0, 0, 100, 100)
            .Build((0, 0, 1000, 1000));

        await Assert.That(Paths(data).Select(_ => _.FillHex!)).IsEquivalentTo(["444400", "555500", "666600"], CollectionOrdering.Matching);
    }

    // 60,000 objects took 24 seconds in a debug build when each looked for its slot from the first.
    [Test]
    public async Task Many_wmf_objects_are_made_in_linear_time()
    {
        var builder = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .RedFill();
        for (var index = 0; index < 60_000; index++)
        {
            builder.Record(0x02FC, 0, 0, 0, 0);
        }

        var data = builder
            .Rectangle(0, 0, 100, 100)
            .Build((0, 0, 1000, 1000));

        var watch = Stopwatch.StartNew();
        await Assert.That(Paths(data)).Count().IsEqualTo(1);
        await Assert.That(watch.Elapsed).IsLessThan(TimeSpan.FromSeconds(5));
    }

    // What CorelDraw, Illustrator and cairo write around each object they clip. The clip itself is not
    // applied, but what is drawn under it and after it is there.
    [Test]
    public async Task A_clip_path_hides_nothing_drawn_after_it()
    {
        var data = new EmfBuilder()
            .Record(33)
            .BeginPathWithSquare(100, 100, 900, 900)
            .Record(60)
            .Record(67, 5)
            .Fill(red)
            .Rectangle(100, 100, 700, 700)
            .Record(34, -1)
            .Fill(0x00FF00)
            .Rectangle(750, 750, 950, 950)
            .Build();

        var paths = Paths(data);
        await Assert.That(paths.Select(Box)).IsEquivalentTo([(100d, 100d, 700d, 700d), (750d, 750d, 950d, 950d)], CollectionOrdering.Matching);
        await Assert.That(paths.Select(_ => _.FillHex!)).IsEquivalentTo(["FF0000", "00FF00"], CollectionOrdering.Matching);
    }

    // Between EndPath and FillPath the path waits: a rectangle drawn there is drawn at once, and first.
    [Test]
    public async Task A_path_is_drawn_when_it_is_filled_and_only_once()
    {
        var data = new EmfBuilder()
            .Fill(red)
            .BeginPathWithSquare(100, 100, 900, 900)
            .Record(60)
            .Rectangle(0, 0, 1000, 50)
            .Record(62, 0, 0, 1000, 1000)
            .Record(62, 0, 0, 1000, 1000)
            .Build();

        await Assert.That(Paths(data).Select(Box)).IsEquivalentTo([(0d, 0d, 1000d, 50d), (100d, 100d, 900d, 900d)], CollectionOrdering.Matching);
    }

    // AbortPath (68), with the bracket open or ended, leaves nothing to fill and no bracket open.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task An_aborted_path_is_not_drawn(bool ended)
    {
        var builder = new EmfBuilder()
            .Fill(red)
            .BeginPathWithSquare(100, 100, 900, 900);
        if (ended)
        {
            builder.Record(60);
        }

        var data = builder
            .Record(68)
            .Record(62, 0, 0, 1000, 1000)
            .Rectangle(0, 0, 500, 500)
            .Build();

        await Assert.That(OnlyBox(data)).IsEqualTo((0, 0, 500, 500));
    }

    // Two squares wound the same way, one inside the other, as a poly-polygon's counts and points.
    static readonly int[] nested = [4, 4, 100, 100, 900, 100, 900, 900, 100, 900, 300, 300, 700, 300, 700, 700, 300, 700];

    // SetPolyFillMode: ALTERNATE until it says otherwise, and part of what SaveDC keeps. GDI+ inks 48% of
    // the page for the ring and 64% for the filled square.
    [Test]
    [Arguments(new[] {0, 0}, true)]
    [Arguments(new[] {19, 1}, true)]
    [Arguments(new[] {19, 2}, false)]
    public async Task An_emf_fills_by_its_fill_mode(int[] mode, bool evenOdd)
    {
        var polygons = new EmfBuilder().Fill(red);
        var path = new EmfBuilder().Fill(red);
        if (mode[0] != 0)
        {
            polygons.Record((uint) mode[0], mode[1]);
            path.Record((uint) mode[0], mode[1]);
        }

        polygons.Record(8, [0, 0, 1000, 1000, 2, 8, .. nested]);
        path.Record(59)
            .Record(8, [0, 0, 1000, 1000, 2, 8, .. nested])
            .Record(60)
            .Record(62, 0, 0, 1000, 1000);

        await Assert.That(Paths(polygons.Build()).Single().EvenOdd).IsEqualTo(evenOdd);
        await Assert.That(Paths(path.Build()).Single().EvenOdd).IsEqualTo(evenOdd);
        await Assert.That(MetafileSvg.Write(polygons.Build(), 100, 100)!.Contains(" fill-rule=\"evenodd\"")).IsEqualTo(evenOdd);
    }

    [Test]
    public async Task A_fill_mode_is_restored_with_the_rest()
    {
        var data = new EmfBuilder()
            .Fill(red)
            .Record(33)
            .Record(19, 2)
            .Record(34, -1)
            .Record(8, [0, 0, 1000, 1000, 2, 8, .. nested])
            .Build();

        await Assert.That(Paths(data).Single().EvenOdd).IsTrue();
    }

    [Test]
    [Arguments(null, true)]
    [Arguments(1, true)]
    [Arguments(2, false)]
    public async Task A_wmf_fills_by_its_fill_mode(int? mode, bool evenOdd)
    {
        var builder = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .RedFill();
        if (mode is { } value)
        {
            builder.Record(0x0106, value);
        }

        var data = builder
            .Record(0x0538, [2, .. nested])
            .Build((0, 0, 1000, 1000));

        await Assert.That(Paths(data).Single().EvenOdd).IsEqualTo(evenOdd);
    }

    // MM_ISOTROPIC: a logical unit is as long down as it is across, so the longer side of the viewport is
    // cut to fit as each extent is set. The boxes are where GDI draws the window's own rectangle.
    [Test]
    public async Task An_isotropic_window_is_scaled_alike_both_ways()
    {
        var wide = Mapped([9, 100, 100], [11, 1000, 500], (0, 0, 100, 100));
        var tall = Mapped([9, 100, 100], [11, 400, 1000], (0, 0, 100, 100));
        var strip = Mapped([9, 200, 50], [11, 1000, 500], (0, 0, 200, 50));
        // The viewport set first is cut to the window it finds, 250mm square, and cut again.
        var viewportFirst = Mapped([11, 1000, 500], [9, 200, 50], (0, 0, 200, 50));

        await Assert.That(OnlyBox(wide)).IsEqualTo((0, 0, 500, 500));
        await Assert.That(OnlyBox(tall)).IsEqualTo((0, 0, 400, 400));
        await Assert.That(OnlyBox(strip)).IsEqualTo((0, 0, 1000, 250));
        await Assert.That(OnlyBox(viewportFirst)).IsEqualTo((0, 0, 500, 125));

        static byte[] Mapped(int[] first, int[] second, (int Left, int Top, int Right, int Bottom) box) =>
            new EmfBuilder()
                .Record(17, 7)
                .Record((uint) first[0], first[1], first[2])
                .Record((uint) second[0], second[1], second[2])
                .Fill(red)
                .Rectangle(box.Left, box.Top, box.Right, box.Bottom)
                .Build();
    }

    [Test]
    public async Task An_isotropic_viewport_that_runs_up_stays_up()
    {
        var data = new EmfBuilder()
            .Record(17, 7)
            .Record(9, 100, 100)
            .Record(11, 1000, -500)
            .Record(12, 0, 1000)
            .Fill(red)
            .Rectangle(0, 0, 100, 100)
            .Build();

        await Assert.That(OnlyBox(data)).IsEqualTo((0, 500, 500, 1000));
    }

    // The other modes keep to GDI's rules for the extents too: MM_ANISOTROPIC maps the window onto the
    // viewport as they are, extents are refused in a mode with units of its own and when one is 0, and
    // MM_ANISOTROPIC keeps those of the mode before it, where MM_TEXT puts back pixels.
    [Test]
    public async Task Extents_count_in_the_mode_they_are_set_in()
    {
        var anisotropic = Box([17, 8], [9, 100, 100], [11, 1000, 500]);
        var before = Box([9, 100, 100], [11, 1000, 500], [17, 8]);
        var nothing = Box([17, 8], [9, 100, 100], [11, 1000, 500], [9, 0, 50]);
        var kept = Box([17, 7], [9, 100, 100], [11, 1000, 500], [17, 8], [11, 1000, 250]);
        var text = Box([17, 8], [9, 100, 100], [11, 1000, 500], [17, 1]);
        // 100 tenths of a millimetre, at 4 pixels to the millimetre and up from the page's foot.
        var tenths = Box([17, 2], [12, 0, 1000]);

        await Assert.That(anisotropic).IsEqualTo((0, 0, 1000, 500));
        await Assert.That(before).IsEqualTo((0, 0, 100, 100));
        await Assert.That(nothing).IsEqualTo((0, 0, 1000, 500));
        await Assert.That(kept).IsEqualTo((0, 0, 1000, 250));
        await Assert.That(text).IsEqualTo((0, 0, 100, 100));
        await Assert.That(tenths).IsEqualTo((0, 960, 40, 1000));

        static (double Left, double Top, double Right, double Bottom) Box(params int[][] records)
        {
            var builder = new EmfBuilder();
            foreach (var record in records)
            {
                builder.Record((uint) record[0], record[1..]);
            }

            return OnlyBox(builder.Fill(red).Rectangle(0, 0, 100, 100).Build());
        }
    }

    [Test]
    public async Task A_window_with_no_size_is_passed_over()
    {
        var box = (0, 0, 1000, 1000);
        var extent = new WmfBuilder().Window(0, 0, 0, 100).RedFill().Rectangle(0, 0, 1000, 500).Build(box);
        var noBox = new WmfBuilder().Window(0, 0, 100, 100).RedFill().Rectangle(0, 0, 100, 50).Build((5, 5, 5, 5));

        await Assert.That(OnlyBox(extent)).IsEqualTo((0, 0, 1000, 500));
        await Assert.That(OnlyBox(noBox)).IsEqualTo((0, 0, 1000, 500));
    }

    // A placeable WMF's window is stretched over its box, whatever its own units and origin are. The
    // boxes are GDI+'s.
    [Test]
    public async Task A_placeable_wmf_maps_its_window_onto_its_box()
    {
        var small = Windowed((0, 0, 100, 100), (0, 0, 1000, 1000), (0, 0, 100, 50));
        var offset = Windowed((0, 0, 1000, 1000), (500, 500, 1500, 1500), (0, 0, 1000, 500));
        var flipped = Windowed((0, 1000, 1000, -1000), (0, 0, 1000, 1000), (0, 1000, 1000, 800));

        await Assert.That(OnlyBox(small)).IsEqualTo((0, 0, 1000, 500));
        await Assert.That(OnlyBox(offset)).IsEqualTo((0, 0, 1000, 500));
        await Assert.That(OnlyBox(flipped)).IsEqualTo((0, 0, 1000, 200));

        static byte[] Windowed((int Left, int Top, int Width, int Height) window, (int, int, int, int) box, (int Left, int Top, int Right, int Bottom) rectangle) =>
            new WmfBuilder()
                .Window(window.Left, window.Top, window.Width, window.Height)
                .RedFill()
                .Rectangle(rectangle.Left, rectangle.Top, rectangle.Right, rectangle.Bottom)
                .Build(box);
    }

    // The box is the window until the file sets one: its origin alone keeps the box's size, and its extent
    // alone starts at the origin a window has by default, 0, not at the box's.
    [Test]
    public async Task A_placeable_box_is_the_window_until_the_file_sets_one()
    {
        var box = (500, 500, 1500, 1500);
        var none = new WmfBuilder().RedFill().Rectangle(600, 600, 1000, 900).Build(box);
        var origin = new WmfBuilder().Record(0x020B, 0, 0).RedFill().Rectangle(0, 0, 1000, 500).Build(box);
        var extent = new WmfBuilder().Record(0x020C, 2000, 2000).RedFill().Rectangle(500, 500, 1500, 1500).Build(box);

        await Assert.That(OnlyBox(none)).IsEqualTo((100, 100, 500, 400));
        await Assert.That(OnlyBox(origin)).IsEqualTo((0, 0, 1000, 500));
        await Assert.That(OnlyBox(extent)).IsEqualTo((250, 250, 750, 750));
    }

    // A window can change part way, and be saved, restored, moved and scaled.
    [Test]
    public async Task A_wmf_window_is_the_one_in_force_when_it_draws()
    {
        var twice = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .RedFill()
            .Record(0x001E)
            .Window(0, 0, 100, 100)
            .Rectangle(50, 50, 100, 100)
            .Record(0x0127, -1)
            .Rectangle(0, 0, 500, 500)
            .Build((0, 0, 1000, 1000));
        var moved = new WmfBuilder()
            .Window(0, 0, 100, 100)
            .Record(0x020F, 50, 40)
            .RedFill()
            .Rectangle(50, 50, 100, 100)
            .Build((0, 0, 1000, 1000));
        var scaled = new WmfBuilder()
            .Window(0, 0, 100, 100)
            .Record(0x0410, 1, 4, 1, 2)
            .RedFill()
            .Rectangle(0, 0, 100, 100)
            .Build((0, 0, 1000, 1000));

        await Assert.That(Paths(twice).Select(Box)).IsEquivalentTo([(500d, 500d, 1000d, 1000d), (0d, 0d, 500d, 500d)], CollectionOrdering.Matching);
        await Assert.That(OnlyBox(moved)).IsEqualTo((100, 0, 600, 500));
        await Assert.That(OnlyBox(scaled)).IsEqualTo((0, 0, 500, 250));
    }

    // Without a box the first window is the frame, in whichever order its two halves come.
    [Test]
    public async Task A_wmf_without_a_box_is_framed_by_its_first_window()
    {
        var data = new WmfBuilder()
            .Record(0x020C, -200, 100)
            .Record(0x020B, 200, 0)
            .RedFill()
            .Rectangle(0, 200, 100, 150)
            .Build();

        // The y axis runs up, so the window's top is where y is 200.
        await Assert.That(OnlyBox(data)).IsEqualTo((0, 0, 1000, 250));
    }

    // Byte 0x92 is the apostrophe of code page 1252, and U+0092, a control character, in Latin-1.
    [Test]
    public async Task Eight_bit_text_is_in_code_page_1252()
    {
        byte[] text = [(byte) 'I', (byte) 't', 0x92, (byte) 's', 0x80, 0xE9];
        var words = Enumerable.Range(0, 3)
            .Select(_ => (int) BitConverter.ToInt16(text, _ * 2))
            .ToArray();
        var textOut = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            .Record(0x0521, [6, .. words, 100, 100])
            .Record(0x0A32, [200, 100, 6, 0, .. words])
            .Build((0, 0, 1000, 1000));
        var extTextOutA = new EmfBuilder()
            .Record(83, 0, 0, 10, 10, 1, 0, 0, 100, 100, 6, 76, 0, 0, 0, 0, 0, 0, BitConverter.ToInt32(text, 0), BitConverter.ToInt16(text, 4))
            .Build();

        await Assert.That(Texts(textOut)).IsEquivalentTo(["It’s€é", "It’s€é"], CollectionOrdering.Matching);
        await Assert.That(Texts(extTextOutA)).IsEquivalentTo(["It’s€é"], CollectionOrdering.Matching);
    }

    // A symbol font's bytes are glyph slots, not letters in a code page.
    [Test]
    public async Task Text_in_a_symbol_font_keeps_its_bytes()
    {
        var data = new WmfBuilder()
            .Window(0, 0, 1000, 1000)
            // LOGFONT: a height, five more words, then the character set (2, SYMBOL_CHARSET) and the face.
            .Record(0x02FB, -300, 0, 0, 0, 400, 0, 0x0200, 0, 0, 'W' | 'i' << 8, 'n' | 'g' << 8, 'd' | 'i' << 8, 'n' | 'g' << 8, 's')
            .Record(0x012D, 0)
            .Record(0x0521, 1, 0x9F, 100, 100)
            .Build((0, 0, 1000, 1000));

        await Assert.That(Texts(data)).IsEquivalentTo(["\u009F"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task A_character_no_xml_can_hold_is_left_out_of_the_svg()
    {
        // ExtTextOutW of "A", U+0001, "<", NUL, U+FFFF and "B", which starts 76 bytes in.
        var data = new EmfBuilder()
            .Record(84, 0, 0, 10, 10, 1, 0, 0, 100, 100, 6, 76, 0, 0, 0, 0, 0, 0, 'A' | 1 << 16, '<', 0xFFFF | 'B' << 16)
            .Build();

        var svg = XDocument.Parse(MetafileSvg.Write(data, 100, 100)!);

        await Assert.That(svg.Root!.Value).IsEqualTo("A<B");
    }

    static List<string> Texts(byte[] data) =>
        [.. MetafileReader.Read(data)!.Items.Cast<MetafileText>().Select(_ => _.Text)];
}
