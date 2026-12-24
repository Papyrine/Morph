using static WrapDrawing;
using static WrapRows;

/// <summary>
/// Text beside the outline of a tight or through wrap: where each line starts right of it, what turns it and what
/// does not, and where text goes that finds no room. The numbers are where Word drew the text, read off its XPS of
/// a document that varies only one thing (Word 16, 2026-12-25; <see cref="WrapProbe"/>), a thousandth further
/// right than a point is and on whole pixels of 0.6pt. Until then text went round the outline's box.
/// </summary>
public class WrapOutlineLayoutTests
{
    // Words of a letter, so that a line may start anywhere
    static readonly string letters = string.Concat(Enumerable.Repeat("a b c d e f g h i j k l m n o p q r s t u v w x y z ", 30));

    // Corners in 21600ths of the drawing, which is 200 by 100pt and 130pt into the measure: 202 to 402
    static readonly (long X, long Y)[] diamond = [(10800, 0), (0, 10800), (10800, 21600), (21600, 10800), (10800, 0)];
    static readonly (long X, long Y)[] triangle = [(0, 0), (0, 21600), (21600, 21600), (0, 0)];
    static readonly (long X, long Y)[] full = [(0, 0), (0, 21600), (21600, 21600), (21600, 0), (0, 0)];

    // Open at the top and at the right, over the middle half
    static readonly (long X, long Y)[] openAbove = [(0, 0), (0, 21600), (21600, 21600), (21600, 0), (16200, 0), (16200, 16200), (5400, 16200), (5400, 0), (0, 0)];
    static readonly (long X, long Y)[] openRight = [(0, 0), (0, 21600), (21600, 21600), (21600, 16200), (5400, 16200), (5400, 5400), (21600, 5400), (21600, 0), (0, 0)];

    static Place Beside((long X, long Y)[] polygon, string wrap = "tight") =>
        new()
        {
            X = 130,
            Wrap = wrap,
            Polygon = polygon
        };

    // Where the text right of the first starts in each row under the paragraph above it; 0 in a row that has none
    static List<double> Starts(LaidOutPage page) =>
    [
        .. WrapProbe.TextLines(page)
            .Skip(1)
            .GroupBy(_ => MathF.Round(_.Baseline, 1))
            .OrderBy(_ => _.Key)
            .Select(_ => _.Count() == 1 ? 0d : _.Max(line => line.Runs[0].X))
    ];

    static async Task StartsAt(LaidOutPage page, params double[] expected)
    {
        await FirstStartsAt(page, expected);

        // And the measure is whole below it
        await Assert.That(Starts(page)[expected.Length]).IsEqualTo(0);
    }

    static async Task FirstStartsAt(LaidOutPage page, params double[] expected)
    {
        var starts = Starts(page);
        for (var i = 0; i < expected.Length; i++)
        {
            await Assert.That(starts[i] * 1.001).IsEqualTo(expected[i]).Within(0.65).Because($"row {i + 1} is there in Word");
        }
    }

    [Test]
    [Arguments("tight", 15)]
    [Arguments("through", 15)]
    [Arguments("tight", 14)]
    [Arguments("tight", 12)]
    public Task Each_line_keeps_off_what_the_outline_reaches_beside_it(string wrap, int mode) =>
        StartsAt(
            Page(Picture(200, 100, Beside(diamond, wrap)) + Text(letters), mode: mode),
            325.5, 348.4, 371.2, 394.6, 402.4, 387.4, 364.6, 341.1, 318.3);

    [Test]
    public async Task The_text_before_it_goes_as_far_as_the_outline_leaves()
    {
        var lines = WrapProbe.TextLines(Page(Picture(200, 100, Beside(diamond)) + Text(letters))).Skip(1).Where(_ => _.X < 80).ToList();
        var ends = lines.Select(_ => _.X + _.Width).ToList();

        // To within a letter and its space of the diamond, and never further into it than the pixel it is drawn on
        for (var row = 0; row < 9; row++)
        {
            var middle = Math.Abs(50 - Math.Clamp(50, row * 11.499, (row + 1) * 11.499));
            var edge = 302 - 100 + middle * 2;
            await Assert.That(ends[row]).IsLessThanOrEqualTo((float) edge + 0.6f);
            await Assert.That(ends[row]).IsGreaterThan((float) edge - 14);
        }
    }

    [Test]
    // The clearances above and below move the two heights the outline is read between, those beside it its edge
    public Task Its_clearances_are_added_to_what_the_outline_reaches() =>
        StartsAt(
            Page(Picture(200, 100, Beside(diamond) with {Distances = (10, 15, 20, 25)}) + Text(letters)),
            375.4, 398.2, 421.6, 422.2, 422.2, 422.2, 422.2, 411.4, 388.6, 365.2, 342.3);

    [Test]
    public Task Taller_text_reads_the_outline_over_its_own_height() =>
        StartsAt(
            Page(Picture(200, 100, Beside(diamond)) + Text(letters, """<w:sz w:val="40"/>""")),
            348.4, 394.6, 402.4, 364.6, 318.3);

    [Test]
    public async Task Only_a_through_wrap_has_text_in_a_gap_with_the_outline_on_both_sides()
    {
        var through = Rows(Page(Picture(200, 100, Beside(openAbove, "through")) + Text(letters)));
        await Reads(through, "72 a-q | 252 r-d | 402 e-v");
        await Assert.That(through[5].Count(_ => _ == '|')).IsEqualTo(2);
        await Assert.That(through[6].Count(_ => _ == '|')).IsEqualTo(1);

        await StartsAt(
            Page(Picture(200, 100, Beside(openAbove)) + Text(letters)),
            402.4, 402.4, 402.4, 402.4, 402.4, 402.4, 402.4, 402.4, 402.4);
    }

    [Test]
    [Arguments("tight")]
    [Arguments("through")]
    // Open at the side, a gap takes text from either
    public Task A_gap_open_to_the_side_is_room_beside_it(string wrap) =>
        StartsAt(
            Page(Picture(200, 100, Beside(openRight, wrap)) + Text(letters)),
            402.4, 402.4, 402.4, 252.2, 252.2, 252.2, 402.4, 402.4, 402.4);

    [Test]
    [Arguments(9900, false)]
    [Arguments(9820, true)]
    // 16.7 and 18.1pt wide: a gap takes text from 18pt on, as the room beside a float does
    public async Task A_gap_has_to_have_the_least_room(int from, bool taken)
    {
        (long X, long Y)[] polygon = [(0, 0), (0, 21600), (21600, 21600), (21600, 0), (21600 - from, 0), (21600 - from, 16200), (from, 16200), (from, 0), (0, 0)];

        await Assert.That(Rows(Page(Picture(200, 100, Beside(polygon, "through")) + Text(letters)))[0].Count(_ => _ == '|')).IsEqualTo(taken ? 2 : 1);
    }

    [Test]
    [Arguments("left", "72")]
    [Arguments("right", "402")]
    [Arguments("largest", "402")]
    public async Task Text_kept_to_one_side_goes_into_no_gap(string side, string start)
    {
        var rows = Rows(Page(Picture(200, 100, Beside(openAbove, "through") with {Side = side}) + Text(letters)));

        await Assert.That(rows[0]).StartsWith($"{start} a-");
        await Assert.That(rows[0]).DoesNotContain("|");
    }

    [Test]
    public async Task The_outline_may_reach_past_the_drawing_and_stay_within_it()
    {
        await StartsAt(
            Page(Picture(200, 100, Beside([(-5400, 0), (-5400, 21600), (27000, 21600), (27000, 0), (-5400, 0)])) + Text(letters)),
            452.3, 452.3, 452.3, 452.3, 452.3, 452.3, 452.3, 452.3, 452.3);
        await StartsAt(
            Page(Picture(200, 100, Beside([(5400, 5400), (5400, 16200), (16200, 16200), (16200, 5400), (5400, 5400)])) + Text(letters)),
            0, 0, 352.6, 352.6, 352.6, 352.6, 352.6);
    }

    [Test]
    public async Task The_outline_turns_with_the_drawing()
    {
        foreach (var mode in (int[]) [12, 14, 15])
        {
            await FirstStartsAt(
                Page(Shape(200, 100, Beside(triangle) with {Y = 60, Rotation = 90}) + Text(letters), mode: mode),
                352.6, 351.4, 345.9, 339.9, 334.5, 328.5, 323.1, 317.1, 311.1, 305.7, 299.7, 294.3, 288.3, 282.3, 276.9);
        }

        await StartsAt(
            Page(Shape(100, 40, Beside(full) with {X = 150, Y = 40, Rotation = 30}) + Text(letters)),
            0, 248.1, 267.9, 288.3, 308.1, 325.5, 324.9, 318.3, 311.7);
    }

    [Test]
    public async Task The_outline_is_flipped_with_the_drawing()
    {
        await FirstStartsAt(
            Page(Shape(200, 100, Beside(triangle) with {FlipHorizontal = true}) + Text(letters)),
            402.4, 402.4, 402.4, 402.4, 402.4, 402.4);
        await FirstStartsAt(
            Page(Shape(200, 100, Beside(triangle) with {FlipVertical = true}) + Text(letters)),
            402.4, 379.6, 356.2, 333.3, 310.5, 287.1, 264.3);
    }

    [Test]
    public Task Effects_are_no_part_of_the_outline() =>
        FirstStartsAt(
            Page(Shape(200, 100, Beside(diamond) with {Effect = (5, 10, 15, 20)}) + Text(letters)),
            325.5, 348.4, 371.2, 394.6, 402.4, 387.4, 364.6);

    [Test]
    // The upper left and the lower right quarter of 100 by 40pt
    public async Task A_group_is_gone_round_by_its_outline()
    {
        (long X, long Y)[] quarters = [(0, 0), (0, 10800), (10800, 10800), (10800, 21600), (21600, 21600), (21600, 10800), (10800, 10800), (10800, 0), (0, 0)];

        await Reads(
            Rows(Page(Group(100, 40, Beside(quarters) with {X = 150}) + Text(WrapProbe.Words))),
            "72 word01-word04 | 271.8 word05-word11",
            "72 word12-word15 | 322.2 word16-word21",
            "72 word22-word26 | 322.2 word27-word32",
            "72 word33-word37 | 322.2 word38-word43",
            "72 word44-word56");
    }

    [Test]
    // 18.7pt tall round one line: the diamond is as tall
    public async Task The_outline_of_a_box_fitted_to_its_text_is_fitted_with_it()
    {
        var content = Shape(200, 100, Beside(diamond), "fitted").Replace("<wps:bodyPr/>", "<wps:bodyPr><a:spAutoFit/></wps:bodyPr>");
        var starts = WrapProbe.TextLines(Page(content + Text(letters)))
            .Where(_ => _.X > 250)
            .Select(_ => _.Runs[0].X * 1.001)
            .ToList();

        await Assert.That(starts).Count().IsEqualTo(2);
        await Assert.That(starts[0]).IsEqualTo(402.4).Within(0.65);
        await Assert.That(starts[1]).IsEqualTo(379.6).Within(0.65);
    }

    [Test]
    [Arguments("square", 30, 30)]
    [Arguments("tight", 30, 34.5)]
    [Arguments("through", 30, 34.5)]
    [Arguments("square", 60, 60)]
    [Arguments("tight", 60, 69)]
    // As wide as the measure: under a box text starts at its foot, and past an outline a whole number of lines down
    public async Task Text_with_no_room_steps_down_line_by_line_past_an_outline(string wrap, double height, double down)
    {
        var page = Page(Picture(468, height, Beside(full, wrap) with {X = 0}) + Text(WrapProbe.Words));

        await Assert.That(WrapProbe.LineOf(page, "word01").Y).IsEqualTo((float) (72 + WrapProbe.Line + down)).Within(0.02f);
    }

    [Test]
    [Arguments("""<w:spacing w:line="360" w:lineRule="auto"/>""", 40, 46)]
    [Arguments("""<w:spacing w:line="720" w:lineRule="auto"/>""", 40, 46)]
    [Arguments("""<w:spacing w:line="400" w:lineRule="exact"/>""", 30, 40)]
    [Arguments("""<w:spacing w:line="140" w:lineRule="exact"/>""", 30, 35)]
    [Arguments("""<w:spacing w:before="400"/>""", 30, 51.5)]
    // By a line without what a multiple adds under it, and with the paragraph's space before
    public async Task What_it_steps_by_is_its_line(string properties, double height, double down)
    {
        var page = Page(Picture(468, height, Beside(full) with {X = 0}) + Text(WrapProbe.Words), properties);

        await Assert.That(WrapProbe.LineOf(page, "word01").Y).IsEqualTo((float) (72 + WrapProbe.Line + down)).Within(0.05f);
    }

    [Test]
    // By what its first word makes of it: 11.5pt a time to 34.5, and 23 a time to 46
    public async Task What_it_steps_by_is_as_tall_as_its_first_word()
    {
        const string big = """<w:sz w:val="40"/>""";
        var picture = Picture(468, 30, Beside(full) with {X = 0});

        await Assert.That(WrapProbe.LineOf(Page(picture + Text("one ") + Text("BIG", big)), "one").Y).IsEqualTo(72 + WrapProbe.Line * 4).Within(0.02f);
        await Assert.That(WrapProbe.LineOf(Page(picture + Text("BIG", big) + Text(" one")), "BIG").Y).IsEqualTo(72 + WrapProbe.Line + 46).Within(0.05f);
    }

    [Test]
    [Arguments("square", 0, "172 172 0 0 0")]
    [Arguments("tight", 0, "172 172 172 0 0")]
    [Arguments("square", 20, "0 172 172 0 0")]
    [Arguments("tight", 20, "0 172 172 172 0")]
    // A picture 40pt tall beside lines of 20: one that starts at the foot of an outline still keeps off it
    public async Task A_line_at_the_foot_of_an_outline_meets_it(string wrap, double down, string expected)
    {
        var page = WrapProbe.Layout(
            WrapProbe.Paragraph(
                Picture(100, 40, Beside(full, wrap) with {X = 0, Y = down}) + Text(WrapProbe.Words),
                """<w:spacing w:line="400" w:lineRule="exact"/>"""))[0];

        await Assert.That(string.Join(' ', WrapProbe.TextLines(page).Take(5).Select(_ => _.X > 100 ? "172" : "0"))).IsEqualTo(expected);
    }

    [Test]
    // One corner, none that can be read, and more than are gone through for every line: the drawing's own box
    public async Task An_outline_that_is_none_is_the_box()
    {
        var one = Picture(100, 40, Beside([(0, 0)]) with {X = 150});
        var unread = Picture(100, 40, Beside(full) with {X = 150})
            .Replace("""<wp:lineTo x="0" """, """<wp:lineTo x="left" """)
            .Replace("""<wp:lineTo x="21600" """, """<wp:lineTo x="right" """);
        var many = Picture(100, 40, Beside([.. Enumerable.Range(0, 1001).Select(_ => (_ * 10L, 0L))]) with {X = 150});

        foreach (var picture in (string[]) [one, unread, many])
        {
            await Reads(
                Rows(Page(picture + Text(WrapProbe.Words))),
                "72 word01-word04 | 322.2 word05-word10",
                "72 word11-word14 | 322.2 word15-word20",
                "72 word21-word24 | 322.2 word25-word30",
                "72 word31-word34 | 322.2 word35-word40",
                "72 word41-word53");
        }
    }

    [Test]
    // 100,000pt of outline with no room beside it, and lines of 0.05pt to step down it by
    public async Task Stepping_down_an_outline_without_end_ends()
    {
        var pages = WrapProbe.Layout(
            WrapProbe.Paragraph("before", """<w:spacing w:line="1" w:lineRule="exact"/>""") +
            WrapProbe.Paragraph(Picture(468, 100000, Beside(full) with {X = 0}) + Text(WrapProbe.Words), """<w:spacing w:line="1" w:lineRule="exact"/>"""));

        await Assert.That(pages.Sum(_ => WrapProbe.TextLines(_).Count)).IsGreaterThan(8);
    }
}
