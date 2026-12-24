using static WrapDrawing;
using static WrapRows;

/// <summary>
/// What text keeps clear of round a float: shapes, groups and text boxes as well as pictures, turned or not, with
/// their effects, behind the text, in a header or footer, and moved with the paragraph they are anchored in. Every
/// row is the one Word set, read off its XPS of a document that varies only it (Word 16, 2026-12-25;
/// <see cref="WrapProbe"/>). Until then only pictures and text boxes turned text, by their unturned size.
/// </summary>
public class WrapShapeLayoutTests
{
    // word01 to word99 twice, enough to pass the foot of anything here
    static readonly string words = $"{WrapProbe.Words} {WrapProbe.Words}";

    // 100 by 40pt, 150pt into the measure: four lines beside it
    static readonly Place middle = new()
    {
        X = 150
    };

    // Four rows round something 100pt wide, 150pt into the measure, and the whole measure below it
    static readonly string[] besideFourLines =
    [
        "72 word01-word04 | 322.2 word05-word10",
        "72 word11-word14 | 322.2 word15-word20",
        "72 word21-word24 | 322.2 word25-word30",
        "72 word31-word34 | 322.2 word35-word40",
        "72 word41-word53"
    ];

    static string Drawing(string kind, double width, double height, Place place) =>
        kind switch
        {
            "picture" => Picture(width, height, place),
            "shape" => Shape(width, height, place),
            "box" => Shape(width, height, place, ""),
            "group" => Group(width, height, place),
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };

    [Test]
    [Arguments("picture", false)]
    [Arguments("shape", false)]
    [Arguments("box", false)]
    [Arguments("group", false)]
    // Behind the text or before it, a drawing that wraps does
    [Arguments("picture", true)]
    [Arguments("shape", true)]
    [Arguments("box", true)]
    [Arguments("group", true)]
    public Task Every_drawing_that_wraps_turns_the_text(string kind, bool behind) =>
        Reads(Rows(Page(Drawing(kind, 100, 40, middle with {Behind = behind}) + Text(words))), besideFourLines);

    [Test]
    [Arguments("picture")]
    [Arguments("shape")]
    [Arguments("group")]
    public Task One_that_does_not_wrap_turns_none(string kind) =>
        Reads(Rows(Page(Drawing(kind, 100, 40, middle with {Wrap = "none"}) + Text(words))), "72 word01-word13");

    [Test]
    [Arguments("shape")]
    [Arguments("group")]
    public async Task One_with_text_above_and_below_it_only_puts_the_text_at_its_foot(string kind)
    {
        var page = Page(Drawing(kind, 100, 40, middle with {Wrap = "topAndBottom"}) + Text(words));

        await Reads(Rows(page), "72 word01-word13");
        await Assert.That(WrapProbe.LineOf(page, "word01").Y).IsEqualTo(72 + WrapProbe.Line + 40).Within(0.01f);
    }

    [Test]
    // The paragraphs below one with a shape and nothing else in it
    public Task The_text_of_later_paragraphs_goes_round_it() =>
        Reads(
            Rows(
                WrapProbe.Layout(
                    WrapProbe.Paragraph("before") +
                    WrapProbe.Paragraph(Shape(100, 60, middle)) +
                    WrapProbe.Paragraph(words))[0]),
            "72 word01-word04 | 322.2 word05-word10",
            "72 word11-word14 | 322.2 word15-word20",
            "72 word21-word24 | 322.2 word25-word30",
            "72 word31-word34 | 322.2 word35-word40",
            "72 word41-word44 | 322.2 word45-word50",
            "72 word51-word63");

    [Test]
    [Arguments("picture", 45, 15)]
    [Arguments("picture", 90, 15)]
    [Arguments("picture", 270, 15)]
    [Arguments("shape", 45, 15)]
    [Arguments("shape", 90, 14)]
    // 40 wide and 100 tall about the middle of a drawing 100 by 40, from 10pt above the paragraph
    public Task One_turned_a_quarter_keeps_the_text_off_the_box_it_is_seen_in(string kind, double rotation, int mode) =>
        Reads(
            Rows(Page(Drawing(kind, 100, 40, middle with {Y = 40, Rotation = rotation}) + Text(words), mode: mode)),
            "72 word01-word05 | 292.2 word06-word12",
            "72 word13-word17 | 292.2 word18-word24",
            "72 word25-word29 | 292.2 word30-word36",
            "72 word37-word41 | 292.2 word42-word48");

    [Test]
    [Arguments("picture", 30, 15)]
    [Arguments("picture", 44, 15)]
    [Arguments("picture", 135, 15)]
    [Arguments("shape", 44, 15)]
    [Arguments("shape", 135, 15)]
    // Word 2007's documents never have it turn
    [Arguments("picture", 90, 12)]
    [Arguments("shape", 90, 12)]
    [Arguments("box", 90, 12)]
    public Task One_turned_less_keeps_it_off_the_box_unturned(string kind, double rotation, int mode) =>
        Reads(
            Rows(Page(Drawing(kind, 100, 40, middle with {Y = 40, Rotation = rotation}) + Text(words), mode: mode)),
            "72 word01-word13",
            "72 word14-word26",
            "72 word27-word39",
            "72 word40-word43 | 322.2 word44-word49",
            "72 word50-word53 | 322.2 word54-word59",
            "72 word60-word63 | 322.2 word64-word69",
            "72 word70-word73 | 322.2 word74-word79",
            "72 word80-word92");

    [Test]
    [Arguments("picture", 15)]
    [Arguments("picture", 12)]
    [Arguments("shape", 15)]
    [Arguments("box", 15)]
    [Arguments("group", 15)]
    // 5pt more at the left, 10 at the top, 15 at the right and 20 at the bottom: 20pt down, it starts with the first line
    public Task Its_effects_are_part_of_it(string kind, int mode) =>
        Reads(
            Rows(Page(Drawing(kind, 100, 40, middle with {Y = 20, Effect = (5, 10, 15, 20)}) + Text(words), mode: mode)),
            "72 word01-word04 | 337.2 word05-word09",
            "72 word10-word13 | 337.2 word14-word18",
            "72 word19-word22 | 337.2 word23-word27",
            "72 word28-word31 | 337.2 word32-word36",
            "72 word37-word40 | 337.2 word41-word45",
            "72 word46-word49 | 337.2 word50-word54",
            "72 word55-word58 | 337.2 word59-word63",
            "72 word64-word76");

    [Test]
    [Arguments("square", 0, 0, "72 word14-word26")]
    [Arguments("tight", 0, 0, "172.2 word14-word23")]
    [Arguments("square", 9, 5, "181.2 word14-word23")]
    // A line across, 20pt down: the second line of text is the one it runs through
    public Task A_line_without_height_turns_text_with_clearances_or_when_it_is_tight(string wrap, double beside, double above, string second) =>
        Reads(
            Rows(Page(Shape(100, 0, new() {Y = 20, Wrap = wrap, Distances = (beside, above, beside, above)}) + Text(words))),
            "72 word01-word13",
            second);

    [Test]
    [Arguments(11.49, "72 word11-word23")]
    [Arguments(11.5, "172.2 word11-word20")]
    // A line of Arial 10 is 11.499pt
    public Task A_float_a_thousandth_of_a_point_past_a_line_turns_the_next(double height, string second) =>
        Reads(Rows(Page(Picture(100, height) + Text(words))), "172.2 word01-word10", second);

    [Test]
    // The tab stops of the older modes stand where they are, past a float or in it, and mode 15's within the room
    [Arguments("right", 468, 523.3)]
    [Arguments("center", 350, 413.7)]
    [Arguments("decimal", 400, 455.3)]
    [Arguments("right", 200, 255.3)]
    [Arguments("left", 200, 272)]
    public async Task A_tab_stop_past_a_float_is_kept_in_the_older_modes(string kind, double stop, double expected)
    {
        // Within the pixel Word draws on
        var properties = $"""<w:tabs><w:tab w:val="{kind}" w:pos="{stop * 20}"/></w:tabs>""";
        var content = Picture(100, 60, x: 150) + Text("ab") + "<w:r><w:tab/></w:r>" + Text("end");

        foreach (var mode in (int[]) [12, 14])
        {
            var run = WrapProbe.TextLines(Page(content, properties, mode))
                .SelectMany(_ => _.Runs)
                .Single(_ => _.Text.Contains("end", StringComparison.Ordinal));
            await Assert.That(run.X).IsEqualTo((float) expected).Within(0.5f);
        }
    }

    [Test]
    [Arguments("picture")]
    [Arguments("shape")]
    [Arguments("box")]
    // 100 by 60pt, 20pt under the top of a header's one line, 36pt from the edge: to 116pt down
    public Task One_in_a_header_turns_the_bodys_text(string kind) =>
        Reads(
            Rows(WrapProbe.Layout(WrapProbe.Paragraph(words), header: WrapProbe.Paragraph(Drawing(kind, 100, 60, middle with {Y = 20}) + Text("header")))[0]),
            besideFourLines);

    [Test]
    // 100 by 60pt, 70pt above a footer's one line
    public async Task One_in_a_footer_turns_the_bodys_text()
    {
        var rows = Rows(
            WrapProbe.Layout(
                WrapProbe.Lines(56) + WrapProbe.Paragraph("over"),
                footer: WrapProbe.Paragraph(Picture(100, 60, middle with {Y = -70, X = 0}) + Text("footer")))[0],
            skip: 0);

        await Assert.That(rows[51]).IsEqualTo("72 line-52");
        await Assert.That(rows[52]).IsEqualTo("172.2 line-53");
        await Assert.That(rows[55]).IsEqualTo("172.2 line-56");
        await Assert.That(rows[56]).IsEqualTo("72 footer");
    }

    [Test]
    // A picture 40pt tall over the header's line leaves the body under that line, 36 + 40 + 11.5pt down
    public async Task A_header_is_as_tall_as_its_float_makes_it()
    {
        var page = WrapProbe.Layout(
            WrapProbe.Paragraph("body"),
            header: WrapProbe.Paragraph(Picture(100, 40, middle with {Wrap = "topAndBottom"}) + Text("header")))[0];

        await Assert.That(WrapProbe.LineOf(page, "header").Y).IsEqualTo(76).Within(0.01f);
        await Assert.That(WrapProbe.LineOf(page, "body").Y).IsEqualTo(76 + WrapProbe.Line).Within(0.01f);
    }

    [Test]
    // Sixty words round a picture in the header take six lines, not the five they have alone
    public async Task A_header_is_as_tall_as_its_text_beside_a_float()
    {
        var page = WrapProbe.Layout(
            WrapProbe.Paragraph("body"),
            header: WrapProbe.Paragraph(Picture(100, 60, middle) + Text(string.Join(' ', words.Split(' ').Take(60)))))[0];

        await Reads(Rows(page, skip: 0), "72 word01-word04 | 322.2 word05-word10");
        await Assert.That(WrapProbe.LineOf(page, "body").Y).IsEqualTo(36 + 6 * WrapProbe.Line).Within(0.01f);
    }

    [Test]
    // Two lines short of the foot of the page, a paragraph kept whole goes to the next with its float
    public async Task A_paragraph_that_moves_to_the_next_page_takes_its_float()
    {
        var pages = WrapProbe.Layout(
            WrapProbe.Lines(54) +
            WrapProbe.Paragraph(Shape(100, 40, middle) + Text(words), "<w:keepLines/>"));

        await Assert.That(WrapProbe.TextLines(pages[0])).Count().IsEqualTo(54);
        await Reads(Rows(pages[1], skip: 0), besideFourLines);
        await Assert.That(pages[0].Items.OfType<PlacedShape>()).IsEmpty();
        await Assert.That(pages[1].Items.OfType<PlacedShape>().Single().Y).IsEqualTo(72).Within(0.01f);
    }

    [Test]
    [Arguments("""w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text" """)]
    [Arguments("""w:w="1000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:x="7000" w:y="1" """)]
    // A picture anchored in a frame, a drop cap or another, turns neither the page's text nor the frame's
    public async Task A_float_of_a_text_frame_turns_no_text(string frame)
    {
        List<string> Beside(string wrap) =>
            Rows(
                WrapProbe.Layout(
                    WrapProbe.Paragraph("before") +
                    WrapProbe.Framed(Picture(100, 60, x: 150, wrap: wrap) + Text("W"), frame) +
                    WrapProbe.Paragraph(words))[0]);

        await Assert.That(string.Join('\n', Beside("square"))).IsEqualTo(string.Join('\n', Beside("none")));
    }

    [Test]
    // Its text is made light, which makes the paragraph anew
    public Task A_shape_in_a_paragraph_shaded_dark_turns_text() =>
        Reads(Rows(Page(Shape(100, 40, middle) + Text(words), """<w:shd w:val="clear" w:color="auto" w:fill="000000"/>""")), besideFourLines);
}
