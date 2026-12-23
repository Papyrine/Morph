/// <summary>
/// The space between the paragraphs of a header, a footer and a note: what the body keeps between its own
/// (<see cref="ParagraphGap"/>), the larger of one's after and the next's before. And what that spacing
/// does where footnotes meet the bottom of a page. Each rule was read off Word's PDFs of documents that
/// vary only it (2026-12-24, some 480 of them); the numbers here are the same rules on 15pt lines.
/// </summary>
public class BandAndNoteSpacingTests
{
    static PageSettings page = new()
    {
        WidthPoints = 400,
        HeightPoints = 400,
        MarginTop = 50,
        MarginBottom = 50,
        MarginLeft = 50,
        MarginRight = 50,
        HeaderDistance = 20,
        FooterDistance = 20
    };

    // Three paragraphs spaced 0/10, 30/20 and 5/0: 30 is kept between the first two and 20 between the
    // others, where adding the two up gave 40 and 25.
    static ParagraphElement[] Mixed(string name) =>
    [
        Paragraph($"{name}1", after: 10),
        Paragraph($"{name}2", before: 30, after: 20),
        Paragraph($"{name}3", before: 5)
    ];

    [Test]
    public async Task A_header_keeps_the_larger_space_between_two_paragraphs()
    {
        var items = Layout([Paragraph("body")], header: Mixed("H")).Pages[0].Items;

        await Assert.That(Top(items, "H2") - Top(items, "H1")).IsEqualTo(45).Within(0.01f);
        await Assert.That(Top(items, "H3") - Top(items, "H2")).IsEqualTo(35).Within(0.01f);
        // The header is 95pt tall from 20pt down the page, and the body clears it.
        await Assert.That(Top(items, "body")).IsEqualTo(115).Within(0.01f);
    }

    [Test]
    public async Task A_footer_stands_as_tall_as_its_kept_spacing()
    {
        var items = Layout([Paragraph("body")], footer: Mixed("F")).Pages[0].Items;

        // 95pt tall, ending 20pt above the page's foot
        await Assert.That(Top(items, "F1")).IsEqualTo(285).Within(0.01f);
        await Assert.That(Top(items, "F2")).IsEqualTo(330).Within(0.01f);
        await Assert.That(Top(items, "F3")).IsEqualTo(365).Within(0.01f);
    }

    [Test]
    public async Task A_footer_counts_the_space_after_an_empty_last_paragraph()
    {
        var empty = new ParagraphElement
        {
            Runs = [],
            Properties = Spaced(0, 24, false)
        };
        var items = Layout([Paragraph("body")], footer: [Paragraph("F1"), empty]).Pages[0].Items;

        await Assert.That(Top(items, "F1")).IsEqualTo(326).Within(0.01f);
    }

    [Test]
    public async Task Contextual_paragraphs_of_a_header_keep_nothing_between_them()
    {
        ParagraphElement[] header =
        [
            Paragraph("H1", after: 30, contextual: true),
            Paragraph("H2", before: 20, after: 40, contextual: true),
            Paragraph("H3", before: 20)
        ];
        var items = Layout([Paragraph("body")], header: header).Pages[0].Items;

        await Assert.That(Top(items, "H2") - Top(items, "H1")).IsEqualTo(15).Within(0.01f);
        // Only the second opts in, so its after goes and the third's before is the excess over it: none.
        await Assert.That(Top(items, "H3") - Top(items, "H2")).IsEqualTo(15).Within(0.01f);
    }

    [Test]
    public async Task A_table_in_a_header_shares_no_spacing()
    {
        var items = Layout([Paragraph("body")], header: [Paragraph("H1", after: 30), Table(), Paragraph("H2", before: 25)]).Pages[0].Items;

        var row = items.OfType<PlacedTableRow>().Single();
        await Assert.That(row.Y - Top(items, "H1")).IsEqualTo(45).Within(0.01f);
        await Assert.That(Top(items, "H2") - (row.Y + row.Height)).IsEqualTo(25).Within(0.01f);
    }

    [Test]
    public async Task A_footnotes_paragraphs_and_neighbouring_footnotes_share_their_spacing()
    {
        var mixed = Mixed("N");
        foreach (var notes in new[] {Notes(mixed), Notes([mixed[0]], [mixed[1]], [mixed[2]])})
        {
            var items = Layout([Citing("body", notes.Footnotes.Count)], notes: notes).Pages[0].Items;

            await Assert.That(Top(items, "N3")).IsEqualTo(335).Within(0.01f);
            await Assert.That(Top(items, "N2")).IsEqualTo(300).Within(0.01f);
            await Assert.That(Top(items, "N1")).IsEqualTo(255).Within(0.01f);
        }
    }

    // The second note's citing line comes later, when the first note's area is already down.
    [Test]
    public async Task A_footnote_added_to_a_page_shares_the_space_after_the_last_one()
    {
        var notes = Notes([Paragraph("N1", after: 10)], [Paragraph("N2", before: 30, after: 5)]);
        var items = Layout([Citing("first", 1), Paragraph("between"), Citing("second", 1, from: 2)], notes: notes).Pages[0].Items;

        await Assert.That(Top(items, "N2")).IsEqualTo(330).Within(0.01f);
        await Assert.That(Top(items, "N1")).IsEqualTo(285).Within(0.01f);

        notes = Notes([Paragraph("N1", after: 10, contextual: true)], [Paragraph("N2", before: 30, after: 5, contextual: true)]);
        items = Layout([Citing("first", 1), Paragraph("between"), Citing("second", 1, from: 2)], notes: notes).Pages[0].Items;

        await Assert.That(Top(items, "N2")).IsEqualTo(330).Within(0.01f);
        await Assert.That(Top(items, "N1")).IsEqualTo(315).Within(0.01f);
    }

    [Test]
    public async Task A_separators_space_after_is_added_to_the_first_notes_before()
    {
        var separator = Separator(before: 20, after: 20);
        var footnotes = Notes([Paragraph("N1", before: 30)]) with {FootnoteSeparator = separator};
        var items = Layout([Citing("body", 1)], notes: footnotes).Pages[0].Items;

        // 20 before, a 15pt line, 20 after, 30 before the note: the rule is on the separator's line
        var rule = items.OfType<PlacedShading>().Single();
        await Assert.That(Top(items, "N1")).IsEqualTo(335).Within(0.01f);
        await Assert.That(rule.Y).IsBetween(270, 285);

        // Under the body the separator's own space before is ignored: the rule is where it is without.
        var ends = Notes() with
        {
            Endnotes = new Dictionary<string, IReadOnlyList<DocumentElement>> {["1"] = [Paragraph("E1", before: 30)]},
            EndnoteSeparator = separator
        };
        items = Layout([Citing("body", 1, endnote: true)], notes: ends).Pages[0].Items;
        await Assert.That(items.OfType<PlacedShading>().Single().Y).IsBetween(65, 80);
        await Assert.That(Top(items, "E1")).IsEqualTo(130).Within(0.01f);
    }

    // 300pt of page: the reference's line and the separator leave 270 for a note of paragraphs 15pt tall
    // with 17 after. Eight stand with their space after them (256pt); the ninth's line would fit but not
    // its 17pt.
    [Test]
    public async Task A_note_runs_over_with_its_last_paragraphs_space_after()
    {
        var notes = Notes([.. Enumerable.Range(0, 12).Select(_ => Paragraph($"N{_}", after: 17))]);
        var pages = Layout([Citing("body", 1)], notes: notes).Pages;

        await Assert.That(Names(pages[0], "N")).IsEqualTo("N0 N1 N2 N3 N4 N5 N6 N7");
        await Assert.That(Top(pages[0].Items, "N7")).IsEqualTo(318).Within(0.01f);
        await Assert.That(Names(pages[1], "N")).IsEqualTo("N8 N9 N10 N11");

        // What the next page opens with keeps the excess of its before over that after.
        notes = Notes([.. Enumerable.Range(0, 12).Select(_ => Paragraph($"N{_}", before: 25, after: 10))]);
        pages = Layout([Citing("body", 1)], notes: notes).Pages;
        var rule = pages[1].Items.OfType<PlacedShading>().Single();
        var first = pages[1].Items.OfType<PlacedLine>().First(_ => Text(_).StartsWith('N'));
        var plain = Layout([Citing("body", 1)], notes: Notes([.. Enumerable.Range(0, 40).Select(_ => Paragraph($"N{_}"))])).Pages[1].Items;
        var closest = plain.OfType<PlacedLine>().First(_ => Text(_).StartsWith('N')).Y - plain.OfType<PlacedShading>().Single().Y;
        await Assert.That(first.Y - rule.Y - closest).IsEqualTo(15).Within(0.01f);
    }

    // Twenty 15pt lines fill the page, eighteen above a one-line note. With 20pt after each, nine fit
    // while the last one's 20 may hang into the margin, and seven where it has to clear the note.
    [Test]
    [Arguments(0, false, 18, 20)]
    [Arguments(20, false, 7, 9)]
    [Arguments(20, true, 18, 20)]
    public async Task A_body_paragraph_fits_its_kept_space_after_above_a_footnote(int after, bool contextual, int noted, int plain)
    {
        var body = Enumerable.Range(1, 30)
            .Select(DocumentElement (_) => _ == 1 ? Citing("B1", 1, after: after, contextual: contextual) : Paragraph($"B{_}", after: after, contextual: contextual))
            .ToList();

        await Assert.That(Names(Layout(body, notes: Notes([Paragraph("N1")])).Pages[0], "B").Split(' ').Length).IsEqualTo(noted);
        await Assert.That(Names(Layout(body).Pages[0], "B").Split(' ').Length).IsEqualTo(plain);
    }

    [Test]
    public async Task Nothing_of_the_body_shares_a_page_a_note_runs_on_from()
    {
        // Each of the note's paragraphs takes 65pt, so a page of them leaves room for a line or two.
        var notes = Notes([.. Enumerable.Range(0, 10).Select(_ => Paragraph($"N{_}", before: 50))]);
        var pages = Layout([Citing("B1", 1), Paragraph("B2"), Paragraph("B3")], notes: notes).Pages;

        await Assert.That(string.Join(" | ", pages.Select(_ => Names(_, "B")))).IsEqualTo("B1 |  | B2 B3");
        await Assert.That(string.Join(" | ", pages.Select(_ => Names(_, "N")))).IsEqualTo("N0 N1 N2 N3 | N4 N5 N6 N7 | N8 N9");
    }

    // A note that ends on a page but leaves less than a line of it gives the body the next one.
    [Test]
    public async Task A_body_line_never_stands_on_a_note_carried_over()
    {
        var notes = Notes([.. Enumerable.Range(0, 37).Select(_ => Paragraph($"N{_}"))]);
        var pages = Layout([Citing("B1", 1), Paragraph("B2")], notes: notes).Pages;

        await Assert.That(string.Join(" | ", pages.Select(_ => Names(_, "B")))).IsEqualTo("B1 |  | B2");
        await Assert.That(Names(pages[1], "N").Split(' ').Length).IsEqualTo(19);
    }

    [Test]
    public async Task A_continuation_separator_is_set_as_the_separator_is()
    {
        var notes = Notes([.. Enumerable.Range(0, 25).Select(_ => Paragraph($"N{_}"))]) with
        {
            FootnoteSeparator = Separator(before: 0, after: 20),
            FootnoteContinuationSeparator = Separator(before: 45, after: 45)
        };
        var pages = Layout([Citing("body", 1)], notes: notes).Pages;

        var gaps = pages.Select(_ => _.Items.OfType<PlacedLine>().First(line => Text(line).StartsWith('N')).Y - _.Items.OfType<PlacedShading>().Single().Y).ToList();
        await Assert.That(gaps.Count).IsEqualTo(2);
        await Assert.That(gaps[1]).IsEqualTo(gaps[0]).Within(0.01f);
    }

    static LaidOutDocument Layout(IReadOnlyList<DocumentElement> body, IReadOnlyList<DocumentElement>? header = null, IReadOnlyList<DocumentElement>? footer = null, DocumentNotes? notes = null) =>
        new Fragmenter(LayoutTestFonts.Measurer)
            .Layout(
                body,
                page,
                header == null ? null : new() {Elements = [.. header]},
                footer == null ? null : new() {Elements = [.. footer]},
                notes: notes);

    static string Text(PlacedLine line) => string.Concat(line.Paragraph.Runs.Select(_ => _.Text));

    static float Top(IReadOnlyList<PlacedItem> items, string name) =>
        items.OfType<PlacedLine>().Single(_ => _.Paragraph.Runs is [{} first, ..] && first.Text == name).Y;

    static string Names(LaidOutPage page, string prefix) =>
        string.Join(' ', page.Items.OfType<PlacedLine>().Select(_ => _.Paragraph.Runs[0].Text).Where(_ => _.StartsWith(prefix, StringComparison.Ordinal)));

    static DocumentNotes Notes(params DocumentElement[][] footnotes) =>
        new(
            footnotes.Select((elements, index) => (elements, index)).ToDictionary(_ => $"{_.index + 1}", IReadOnlyList<DocumentElement> (_) => _.elements),
            new Dictionary<string, IReadOnlyList<DocumentElement>>(),
            Separator(0, 0),
            Separator(0, 0),
            Separator(0, 0),
            Separator(0, 0));

    static ParagraphElement Separator(double before, double after) =>
        new()
        {
            Runs = [],
            Properties = Spaced(before, after, false)
        };

    static TableElement Table() =>
        new()
        {
            Properties = new(),
            Rows =
            [
                new()
                {
                    Cells =
                    [
                        new()
                        {
                            Content = [Paragraph("cell")],
                            Properties = new()
                        }
                    ]
                }
            ]
        };

    static ParagraphElement Paragraph(string text, double before = 0, double after = 0, bool contextual = false) =>
        new()
        {
            Runs = [Run(text)],
            Properties = Spaced(before, after, contextual)
        };

    static ParagraphElement Citing(string text, int count, int from = 1, double after = 0, bool contextual = false, bool endnote = false) =>
        new()
        {
            Runs =
            [
                Run(text),
                .. Enumerable.Range(from, count).Select(_ => new Run
                {
                    Text = "*",
                    Properties = new()
                    {
                        FontFamily = "Aptos",
                        FontSizePoints = 11
                    },
                    FootnoteReferenceId = endnote ? null : $"{_}",
                    EndnoteReferenceId = endnote ? $"{_}" : null
                })
            ],
            Properties = Spaced(0, after, contextual)
        };

    static Run Run(string text) =>
        new()
        {
            Text = text,
            Properties = new()
            {
                FontFamily = "Aptos",
                FontSizePoints = 11
            }
        };

    static ParagraphProperties Spaced(double before, double after, bool contextual) =>
        new()
        {
            SpacingBeforePoints = before,
            SpacingAfterPoints = after,
            ContextualSpacing = contextual,
            LineSpacingRule = LineSpacingRule.Exactly,
            LineSpacingPoints = 15,
            WidowControl = false
        };
}
