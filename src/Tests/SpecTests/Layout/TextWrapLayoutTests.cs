/// <summary>
/// Text beside a float, line by line: which lines it narrows and to what, the text on both sides of one in the
/// middle, and what indents, tabs, lists, breaks, alignment, spacing and shading do there. Every row is the one
/// Word set, read off its XPS of a document that varies only it (Word 16, 2026-12-25;
/// <see cref="WrapProbe"/>). Until then a paragraph kept the one band its first line was given, to its end.
/// </summary>
public class TextWrapLayoutTests
{
    // 100 by 60pt, 150pt into the measure: 6 lines beside it, 150pt of room before it and 218 after
    static string Middle => WrapDrawing.Picture(100, 60, x: 150);
    static string AtLeft => WrapDrawing.Picture(100, 60);

    static string Text(string text, string properties = "") =>
        $"""<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>""";

    const string tab = "<w:r><w:tab/></w:r>";
    const string lineBreak = "<w:r><w:br/></w:r>";

    // The rows of a page after the paragraph above the text, one string each: where every stretch of the row
    // starts, with its first and last word. Rows are told apart by their baselines.
    static List<string> Rows(LaidOutPage page, int skip = 1) =>
    [
        .. WrapProbe.TextLines(page)
            .Skip(skip)
            .GroupBy(_ => MathF.Round(_.Baseline, 1))
            .OrderBy(_ => _.Key)
            .Select(_ => string.Join(" | ", _.OrderBy(line => line.X).Select(Stretch)))
    ];

    static string Stretch(PlacedLine line)
    {
        var words = WrapProbe.TextOf(line).Split(' ');
        var start = line.Runs[0].X.ToString("0.#", CultureInfo.InvariantCulture);
        return words.Length == 1 ? $"{start} {words[0]}" : $"{start} {words[0]}-{words[^1]}";
    }

    static LaidOutPage Page(string content, string properties = "", int mode = 15) =>
        WrapProbe.Layout(WrapProbe.Paragraph("before") + WrapProbe.Paragraph(content, properties) + WrapProbe.Paragraph("tail"), mode)[0];

    static async Task Reads(List<string> rows, params string[] expected) =>
        await Assert.That(string.Join('\n', rows.Take(expected.Length))).IsEqualTo(string.Join('\n', expected));

    [Test]
    public Task Both_sides_of_a_float_in_the_middle_take_text_and_the_measure_is_whole_below_it() =>
        Reads(
            Rows(Page(Middle + Text(WrapProbe.Words))),
            "72 word01-word04 | 322.2 word05-word10",
            "72 word11-word14 | 322.2 word15-word20",
            "72 word21-word24 | 322.2 word25-word30",
            "72 word31-word34 | 322.2 word35-word40",
            "72 word41-word44 | 322.2 word45-word50",
            "72 word51-word54 | 322.2 word55-word60",
            "72 word61-word73",
            "72 word74-word86",
            "72 word87-word99",
            "72 tail");

    [Test]
    public async Task The_stretches_of_a_row_are_lines_of_the_paragraph_in_the_order_they_are_read()
    {
        var lines = WrapProbe.TextLines(Page(Middle + Text(WrapProbe.Words))).Skip(1).SkipLast(1).ToList();

        await Assert.That(string.Join(' ', lines.Select(_ => _.LineIndex))).IsEqualTo(string.Join(' ', Enumerable.Range(0, lines.Count)));
        await Assert.That(lines[0].Y).IsEqualTo(lines[1].Y);
        await Assert.That(lines[2].Y - lines[0].Y).IsEqualTo(WrapProbe.Line).Within(0.01f);
    }

    [Test]
    [Arguments("left", "72 word01-word04", "72 word25-word37")]
    [Arguments("right", "322.2 word01-word06", "72 word37-word49")]
    [Arguments("largest", "322.2 word01-word06", "72 word37-word49")]
    public async Task One_side_may_be_all_that_takes_text(string side, string first, string below)
    {
        var rows = Rows(Page(WrapDrawing.Picture(100, 60, x: 150, side: side) + Text(WrapProbe.Words)));

        await Assert.That(rows[0]).IsEqualTo(first);
        await Assert.That(rows[6]).IsEqualTo(below);
    }

    [Test]
    // The larger side is the left one of a float nearer the right margin
    public async Task The_largest_side_is_the_wider() =>
        await Assert.That(Rows(Page(WrapDrawing.Picture(100, 60, x: 250, side: "largest") + Text(WrapProbe.Words)))[0]).IsEqualTo("72 word01-word07");

    [Test]
    [Arguments(17.9, 14, false)]
    [Arguments(18, 14, true)]
    [Arguments(17.9, 15, false)]
    [Arguments(18, 15, true)]
    // Word's least room beside a drawing, before it and after it alike
    public async Task Eighteen_points_are_the_least_that_take_text(double room, int mode, bool taken)
    {
        const string letters = "a b c d e f g h i j k l m n o p q r s t u v w x y z a b c d e f g h i j k l m n o p q r s t u v w x y z a b c d e f g h i j k l m n";
        var before = Rows(Page(WrapDrawing.Picture(100, 60, x: room) + Text(letters), mode: mode));
        var after = Rows(Page(WrapDrawing.Picture(468 - 100 - room, 60, x: 100) + Text(letters), mode: mode));

        await Assert.That(before[0].StartsWith("72 ", StringComparison.Ordinal)).IsEqualTo(taken);
        await Assert.That(after[0].Contains('|')).IsEqualTo(taken);
    }

    [Test]
    public Task Two_floats_leave_three_stretches_and_what_the_shorter_leaves_below_it() =>
        Reads(
            Rows(Page(WrapDrawing.Picture(60, 60, x: 100) + WrapDrawing.Picture(60, 30, x: 250) + Text(WrapProbe.Words))),
            "72 word01-word02 | 232.2 word03-word04 | 382.2 word05-word08",
            "72 word09-word10 | 232.2 word11-word12 | 382.2 word13-word16",
            "72 word17-word18 | 232.2 word19-word20 | 382.2 word21-word24",
            "72 word25-word26 | 232.2 word27-word34");

    [Test]
    // 10pt between them take nothing until the second has ended
    public Task Floats_that_stand_close_leave_nothing_between_them() =>
        Reads(
            Rows(Page(WrapDrawing.Picture(60, 60, x: 100) + WrapDrawing.Picture(60, 30, x: 170) + Text(WrapProbe.Words))),
            "72 word01-word02 | 301.8 word03-word08",
            "72 word09-word10 | 301.8 word11-word16",
            "72 word17-word18 | 301.8 word19-word24",
            "72 word25-word26 | 232.2 word27-word34");

    [Test]
    // Text only left of the one and only right of the other is text nowhere, until the first of them ends
    public async Task Floats_that_leave_no_side_in_common_put_the_text_below_the_first_to_end()
    {
        var page = Page(WrapDrawing.Picture(60, 60, x: 100, side: "left") + WrapDrawing.Picture(60, 30, x: 300, side: "right") + Text(WrapProbe.Words));

        await Reads(Rows(page), "72 word01-word02", "72 word03-word04", "72 word05-word06", "72 word07-word19");
        await Assert.That(WrapProbe.LineOf(page, "word01").Y).IsEqualTo(72 + WrapProbe.Line + 30).Within(0.01f);
    }

    [Test]
    // Beside a float at the margin, whose clearances are the anchor's, whatever the wrap itself says
    public async Task The_clearances_are_the_anchors()
    {
        var distances = (10, 8, 20, 12);
        var own = $"""distT="{12700}" distB="{25400}" distL="{381000}" distR="{38100}" """;
        var expected = Rows(Page(WrapDrawing.Picture(100, 40, x: 150, y: 20, distances: distances) + Text(WrapProbe.Words)));

        await Reads(expected, "72 word01-word13", "72 word14-word17 | 342 word18-word22", "72 word23-word26 | 342 word27-word31");
        await Reads(Rows(Page(WrapDrawing.Picture(100, 40, x: 150, y: 20, distances: distances, wrapAttributes: own) + Text(WrapProbe.Words))), [.. expected]);
    }

    [Test]
    // What a multiple adds under a line is no part of the line that a float 12 or 18pt down has to meet, and
    // the whole box of an exact one is
    [Arguments("""w:line="480" w:lineRule="auto" """, 12, "72 word01-word13")]
    [Arguments("""w:line="480" w:lineRule="auto" """, 18, "72 word01-word13")]
    [Arguments("""w:line="600" w:lineRule="exact" """, 18, "72 word01-word04 | 322.2 word05-word10")]
    [Arguments("""w:line="600" w:lineRule="atLeast" """, 18, "72 word01-word04 | 322.2 word05-word10")]
    [Arguments("""w:line="240" w:lineRule="auto" """, 11, "72 word01-word04 | 322.2 word05-word10")]
    [Arguments("""w:line="240" w:lineRule="auto" """, 12, "72 word01-word13")]
    public async Task A_line_is_beside_the_float_its_own_box_meets(string spacing, double top, string first) =>
        await Assert.That(Rows(Page(WrapDrawing.Picture(100, 40, x: 150, y: top) + Text(WrapProbe.Words), $"<w:spacing {spacing}/>"))[0]).IsEqualTo(first);

    [Test]
    // The word is 34.5pt tall and the picture starts 20 down, which a line of the other words would clear
    public async Task A_row_a_tall_word_grows_into_a_float_goes_round_it()
    {
        const string size = """<w:sz w:val="60"/>""";
        var page = Page(WrapDrawing.Picture(100, 60, x: 150, y: 20) + Text("word01 word02 word03 word04 ") + Text("BIG", size) + Text(" " + WrapProbe.Words));
        var lines = WrapProbe.TextLines(page);

        await Reads(Rows(page), "72 word01-word04 | 322.2 BIG-word04", "72 word05-word08 | 322.2 word09-word14");
        await Assert.That(lines[1].Baseline).IsEqualTo(lines[2].Baseline);
        await Assert.That(lines[3].Y - lines[1].Y).IsEqualTo(34.5f).Within(0.1f);
    }

    [Test]
    // The space before is the line's own: a float it meets narrows the line, which itself stands clear of it
    public async Task The_space_before_a_paragraph_counts_as_its_first_lines()
    {
        const string spaced = """<w:spacing w:before="800"/>""";
        await Reads(Rows(Page(WrapDrawing.Picture(100, 20) + Text(WrapProbe.Words), spaced)), "172.2 word01-word10", "72 word11-word23");

        // With no room beside the float the space comes again below it
        var page = Page(WrapDrawing.Picture(468, 20) + Text(WrapProbe.Words), spaced);
        await Assert.That(WrapProbe.LineOf(page, "word01").Y).IsEqualTo(72 + WrapProbe.Line + 20 + 40).Within(0.01f);
    }

    [Test]
    // The space after the paragraph before is no part of it: 20 after and 40 before leave 20 below the float
    public async Task The_space_after_the_paragraph_above_stays_above_the_float()
    {
        var pages = WrapProbe.Layout(
            WrapProbe.Paragraph(WrapDrawing.Picture(468, 40, y: 14) + Text("one"), """<w:spacing w:after="400"/>""") +
            WrapProbe.Paragraph("next", """<w:spacing w:before="800"/>"""));

        await Assert.That(WrapProbe.LineOf(pages[0], "next").Y).IsEqualTo(72 + 14 + 40 + 20).Within(0.01f);
    }

    [Test]
    // The indents count from the column: a first line starts at the float's edge and its own indent on, one
    // that hangs at the later of the two
    [Arguments("""w:left="600" w:firstLine="800" """, false, "142.2 word01-word02 | 322.2 word03-word08", "102 word09-word11 | 322.2 word12-word17")]
    [Arguments("""w:left="600" w:firstLine="800" """, true, "211.8 word01-word09", "172.2 word10-word19")]
    [Arguments("""w:left="800" w:hanging="600" """, false, "82.2 word01-word04 | 322.2 word05-word10", "112.2 word11-word13 | 322.2 word14-word19")]
    [Arguments("""w:left="800" w:hanging="600" """, true, "172.2 word01-word10", "172.2 word11-word20")]
    [Arguments("""w:left="2600" w:right="2600" """, false, "322.2 word01-word02", "322.2 word03-word04")]
    public async Task Indents_count_from_the_column(string indent, bool atLeft, string first, string second) =>
        await Reads(Rows(Page((atLeft ? AtLeft : Middle) + Text(WrapProbe.Words), $"<w:ind {indent}/>")), first, second);

    const string numbering =
        """<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>""";

    [Test]
    // The number starts where text may, and the text at the next stop from there; the lines after start at the
    // float's edge
    [Arguments(100, 0, "172.2 item-word08", 216, "172.2 word09-word18")]
    [Arguments(80, 0, "151.8 item-word09", 180, "151.8 word10-word19")]
    [Arguments(100, 30, "202.2 item-word08", 216, "202.2 word09-word17")]
    [Arguments(100, 150, "72 item-word02 | 322.2 word03-word08", 108, "108 word09-word11 | 322.2 word12-word17")]
    public async Task A_list_starts_its_number_at_the_edge_of_the_float(double width, double left, string first, double text, string second)
    {
        var body = WrapProbe.Paragraph("before") +
                   WrapProbe.Paragraph(WrapDrawing.Picture(width, 60, x: left) + Text("item one " + WrapProbe.Words), """<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>""");
        var page = WrapProbe.Layout(body, numbering: numbering)[0];
        var line = WrapProbe.LineOf(page, "1.");

        await Reads([.. Rows(page).Select(_ => _.Replace("1.item", "item"))], first, second);
        await Assert.That(line.Runs[1].X).IsEqualTo((float) text).Within(0.7f);
    }

    [Test]
    // The bullet's own 36pt do not fit the 30 before the float
    public async Task A_number_goes_to_the_next_stretch_with_its_text() =>
        await Reads(
            [
                .. Rows(WrapProbe.Layout(
                    WrapProbe.Paragraph("before") + WrapProbe.Paragraph(WrapDrawing.Picture(100, 60, x: 30) + Text(WrapProbe.Words), """<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"""),
                    numbering: numbering)[0]).Select(_ => _.Replace("1.word", "word"))
            ],
            "202.2 word01-word09");

    [Test]
    // The stops are the column's. One in reach is gone to; one past the stretch takes the text to the next.
    public async Task Tabs_go_to_the_columns_stops()
    {
        const string stops = """<w:tabs><w:tab w:val="left" w:pos="1600"/><w:tab w:val="left" w:pos="5600"/></w:tabs>""";
        var page = Page(Middle + Text("A") + tab + Text("B") + tab + Text("C " + WrapProbe.Words), stops);
        var lines = WrapProbe.TextLines(page);

        await Assert.That(lines[1].Runs.First(_ => _.Text.StartsWith('B')).X).IsEqualTo(151.8f).Within(0.1f);
        await Assert.That(lines[2].Runs.First(_ => _.Text.StartsWith('C')).X).IsEqualTo(352.2f).Within(0.1f);
    }

    [Test]
    [Arguments("right", 468)]
    [Arguments("right", 200)]
    [Arguments("center", 350)]
    [Arguments("decimal", 400)]
    // A right, centre or decimal stop past the stretch is one at its end, 150pt from the margin
    public async Task An_aligned_stop_past_the_float_is_at_the_floats_edge(string kind, int position)
    {
        var page = Page(Middle + Text("ab") + tab + Text("end"), $"""<w:tabs><w:tab w:val="{kind}" w:pos="{position * 20}"/></w:tabs>""");
        var run = WrapProbe.TextLines(page)[1].Runs.Single(_ => _.Text == "end");

        await Assert.That(run.X + run.Width).IsEqualTo(222).Within(1f);
    }

    [Test]
    public Task A_word_that_fits_no_stretch_goes_to_the_next_and_then_below() =>
        Reads(
            Rows(Page(WrapDrawing.Picture(200, 40, x: 200) + Text("aa bb " + new string('W', 60)))),
            "72 aa-bb",
            // Cut at the whole measure, and nowhere shorter
            $"72 {new string('W', 49)}",
            $"72 {new string('W', 11)}");

    [Test]
    // 51pt words in 40pt of room and in 60
    public async Task Long_words_leave_a_side_that_is_too_narrow_empty()
    {
        var words = string.Join(' ', Enumerable.Repeat("wonderfully", 30));

        await Assert.That(Rows(Page(WrapDrawing.Picture(100, 40, x: 40) + Text(words)))[0]).IsEqualTo("211.8 wonderfully-wonderfully");
        await Assert.That(Rows(Page(WrapDrawing.Picture(100, 40, x: 60) + Text(words)))[0]).IsEqualTo("72 wonderfully | 232.2 wonderfully-wonderfully");
    }

    [Test]
    public Task A_line_break_goes_on_beside_the_float_and_a_paragraph_starts_a_row() =>
        Reads(
            Rows(WrapProbe.Layout(
                WrapProbe.Paragraph("before") +
                WrapProbe.Paragraph(Middle + Text("one") + lineBreak + Text("two") + lineBreak + Text("three")) +
                WrapProbe.Paragraph("four") +
                WrapProbe.Paragraph("five"))[0]),
            "72 one | 322.2 two",
            "72 three",
            "72 four",
            "72 five");

    [Test]
    [Arguments("center", "77.4 word01-word04 | 325.8 word05-word10")]
    [Arguments("right", "82.8 word01-word04 | 330 word05-word10")]
    public async Task Text_is_aligned_in_the_stretch_it_has(string alignment, string row) =>
        await Assert.That(Rows(Page(Middle + Text(WrapProbe.Words), $"""<w:jc w:val="{alignment}"/>"""))[0]).IsEqualTo(row);

    [Test]
    public async Task A_justified_stretch_is_filled()
    {
        var lines = WrapProbe.TextLines(Page(Middle + Text(WrapProbe.Words), """<w:jc w:val="both"/>"""));

        await Assert.That(lines[1].Runs[^1].X + lines[1].Runs[^1].Width).IsEqualTo(222).Within(0.7f);
        await Assert.That(lines[2].Runs[^1].X + lines[2].Runs[^1].Width).IsEqualTo(540).Within(0.7f);
    }

    [Test]
    // The right side first, and each stretch at its own right
    public async Task Right_to_left_text_starts_on_the_right()
    {
        var lines = WrapProbe.TextLines(Page(Middle + Text(WrapProbe.Words), "<w:bidi/>"));

        await Assert.That(WrapProbe.TextOf(lines[2])).IsEqualTo("word01 word02 word03 word04 word05 word06");
        await Assert.That(WrapProbe.TextOf(lines[1])).IsEqualTo("word07 word08 word09 word10");
        await Assert.That(lines[1].X + lines[1].Width).IsEqualTo(222).Within(0.7f);
        await Assert.That(lines[2].X + lines[2].Width).IsEqualTo(540).Within(0.7f);
    }

    [Test]
    public async Task Shading_covers_each_stretch_and_not_the_float()
    {
        var bands = Page(Middle + Text(WrapProbe.Words), """<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>""").Items.OfType<PlacedShading>().ToList();

        await Assert.That(bands[0].X).IsEqualTo(72);
        await Assert.That(bands[0].Width).IsEqualTo(150);
        await Assert.That(bands[1].X).IsEqualTo(322);
        await Assert.That(bands[1].Width).IsEqualTo(218);
        await Assert.That(bands[12].Width).IsEqualTo(468);
    }

    [Test]
    // The cap stands where it would without the float, and the lines beside both of them keep clear of both
    [Arguments(150, "101.4 word01-word03 | 322.2 word04-word09", "72 word28-word31 | 322.2 word32-word37")]
    [Arguments(0, "172.2 word01-word10", "172.2 word31-word40")]
    public async Task A_drop_cap_and_a_float_both_narrow_the_lines(double left, string first, string fourth)
    {
        var cap = WrapProbe.Paragraph(Text("W", """<w:sz w:val="62"/>"""), """<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:line="690" w:lineRule="exact"/>""");
        var page = WrapProbe.Layout(WrapProbe.Paragraph("before") + cap + WrapProbe.Paragraph(WrapDrawing.Picture(100, 60, x: left) + Text(WrapProbe.Words)))[0];
        var rows = Rows(page).Where(_ => !_.EndsWith(" W", StringComparison.Ordinal)).ToList();

        await Assert.That(WrapProbe.LineOf(page, "W").X).IsEqualTo(72);
        await Assert.That(rows[0]).IsEqualTo(first);
        await Assert.That(rows[3]).IsEqualTo(fourth);
    }

    [Test]
    // Only the line that is beside it: 100pt of the page's foot, the rest of the text on a page with no float
    public async Task Text_goes_on_at_the_whole_measure_on_the_next_page()
    {
        var pages = WrapProbe.Layout(WrapProbe.Lines(54) + WrapProbe.Paragraph(WrapDrawing.Picture(100, 20, x: 150) + Text(WrapProbe.Words)));

        await Reads(Rows(pages[0], skip: 54), "72 word01-word04 | 322.2 word05-word10", "72 word11-word14 | 322.2 word15-word20");
        await Reads(Rows(pages[1], skip: 0), "72 word21-word33");
    }

    [Test]
    // A picture a header hangs over the page's top stands in the way of a paragraph that starts on the page
    // before, and only there
    public async Task Text_that_comes_from_the_page_before_goes_round_the_next_pages_frame()
    {
        const string frame = """w:w="2000" w:h="400" w:hRule="exact" w:wrap="around" w:vAnchor="page" w:hAnchor="margin" w:x="1" w:y="1441" """;
        var pages = WrapProbe.Layout(
            WrapProbe.Lines(54) + WrapProbe.Paragraph(WrapProbe.Words),
            header: WrapProbe.Framed("FRAME", frame) + WrapProbe.Paragraph("header"));

        await Reads(Rows(pages[1]), "72 FRAME | 172.2 word27-word36", "172.2 word37-word46", "72 word47-word59");
    }

    [Test]
    // Two columns of 216pt with the picture over the gap: it narrows both
    public async Task A_float_over_two_columns_is_beside_the_text_of_both()
    {
        const string columns = """<w:cols w:num="2" w:space="720"/>""";
        const string columnBreak = """<w:r><w:br w:type="column"/></w:r>""";
        var body = WrapProbe.Paragraph(WrapDrawing.Picture(100, 60, x: 184, y: 40) + Text(WrapProbe.Words)) + WrapProbe.Paragraph(columnBreak + Text(WrapProbe.Words));
        var file = WrapProbe.Build(body);
        using var stream = new MemoryStream();
        stream.Write(file);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            package.MainDocumentPart!.Document!.Body!.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.SectionProperties>()!.InnerXml += columns.Replace("<w:cols", """<w:cols xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" """);
        }

        var rows = Rows(WrapProbe.Layout(new DocumentParser().Parse(new MemoryStream(stream.ToArray())))[0], skip: 0);
        await Reads(rows, "72 word01-word06 | 324 word01-word06", "72 word07-word12 | 324 word07-word12", "72 word13-word18 | 324 word13-word18", "72 word19-word23 | 355.8 word19-word23");
    }

    [Test]
    public async Task A_row_is_numbered_once()
    {
        var file = WrapProbe.Build(WrapProbe.Paragraph("before") + WrapProbe.Paragraph(Middle + Text(WrapProbe.Words)));
        using var stream = new MemoryStream();
        stream.Write(file);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            package.MainDocumentPart!.Document!.Body!.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.SectionProperties>()!
                .AppendChild(new DocumentFormat.OpenXml.Wordprocessing.LineNumberType { CountBy = 1 });
        }

        var lines = WrapProbe.TextLines(WrapProbe.Layout(new DocumentParser().Parse(new MemoryStream(stream.ToArray())))[0]);
        await Assert.That(string.Join('/', lines.Take(5).Select(_ => _.Runs[0].Text.Split(' ')[0]))).IsEqualTo("1/2/word05/3/word15");
    }
}
