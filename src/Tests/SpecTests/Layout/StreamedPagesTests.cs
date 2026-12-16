using System.Runtime.CompilerServices;

/// <summary>
/// <see cref="Fragmenter.Pages"/> hands each page on once nothing can change it, at the end of the
/// element it ends in or, in a table, once the next row has started, and lets it go, so an image or PDF
/// export paints a long document without holding
/// it laid out whole (<see cref="StreamedPages"/>). The pages are those <see cref="Fragmenter.Layout"/>
/// lays out, and the images and PDF those painted from the whole layout. A document whose pages read what only
/// the whole flow knows (the page total, a body page field, chapter numbers) has them all come at the
/// end, but for one whose headers or footers read the page total past
/// <see cref="Fragmenter.HeldPages"/> pages: one flow counts its pages, letting each go, and a second
/// hands them on.
/// </summary>
public class StreamedPagesTests
{
    static readonly string fonts = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath;

    // A measurer of the test's own: Pages has it forget what it measured, which the shared one should not
    static CanonicalParagraphMeasurer Measurer() =>
        new(LayoutTestFonts.Resolve);

    static LaidOutDocument Layout(ParsedDocument document) =>
        new Fragmenter(Measurer(), document.Compatibility)
            .Layout(
                document.Elements,
                document.PageSettings,
                document.Header,
                document.Footer,
                document.FirstPageHeader,
                document.FirstPageFooter,
                document.EvenPageHeader,
                document.EvenPageFooter,
                DocumentNotes.From(document),
                document.Bookmarks);

    // The pages as they came, with how many pages the flow had finished when each came, how many came
    // before the flow ended, and the count it ended with
    sealed record Came(List<LaidOutPage> Pages, List<int> FinishedWhenCome, int BeforeTheEnd, int? Total);

    static Came Come(ParsedDocument document, int? held = null, int? lastPage = null, bool bands = true)
    {
        var finished = 0;
        int? total = null;
        var pages = new List<LaidOutPage>();
        var finishedWhenCome = new List<int>();
        var before = 0;
        var flow = FragmenterOf(document, Measurer(), held)
            .Pages(document, _ => finished = _, lastPage, _ => total = _, bands: bands);
        foreach (var page in flow)
        {
            pages.Add(page);
            finishedWhenCome.Add(finished);
            if (total == null)
            {
                before++;
            }
        }

        return new(pages, finishedWhenCome, before, total);
    }

    // A fragmenter holding at most `held` pages of a document whose bands read the page count, or
    // Pages' own number of them
    static Fragmenter FragmenterOf(ParsedDocument document, CanonicalParagraphMeasurer measurer, int? held = null)
    {
        if (held is { } most)
        {
            return new(measurer, document.Compatibility)
            {
                HeldPages = most
            };
        }

        return new(measurer, document.Compatibility);
    }

    static ParsedDocument Paragraphs(int count = 300, HeaderFooterContent? footer = null, IEnumerable<DocumentElement>? body = null, PageSettings? settings = null) =>
        new()
        {
            PageSettings = settings ?? new(),
            Elements = [.. body ?? Enumerable.Range(0, count).Select(_ => Para(TextRun($"Paragraph {_:000}")))],
            Footer = footer
        };

    static HeaderFooterContent Band(params Run[] runs) =>
        new()
        {
            Elements = [Para(runs)]
        };

    static Run Field(PageFieldKind kind) =>
        new()
        {
            Text = "1",
            Properties = new(),
            PageField = kind
        };

    // What a page is: its number, size, and each item's kind, place and text, and what a clip group holds
    static List<string> Signature(LaidOutPage page) =>
    [
        $"page {page.Number} {page.Settings.WidthPoints}x{page.Settings.HeightPoints}",
        .. page.Items.Select(Signature)
    ];

    static string Signature(PlacedItem item)
    {
        var text = "";
        if (item is PlacedLine line)
        {
            text = string.Concat(line.Runs.Select(_ => _.Text));
        }
        else if (item is PlacedClipGroup group)
        {
            text = $"[{string.Join("; ", group.Items.Select(Signature))}]";
        }

        return $"{item.GetType().Name} {item.X} {item.Y} {item.Width} {item.Height} {text}";
    }

    static async Task AssertSamePages(IReadOnlyList<LaidOutPage> streamed, IReadOnlyList<LaidOutPage> whole)
    {
        await Assert.That(streamed.Count).IsEqualTo(whole.Count);
        for (var index = 0; index < whole.Count; index++)
        {
            await Assert.That(string.Join('\n', Signature(streamed[index]))).IsEqualTo(string.Join('\n', Signature(whole[index])));
        }
    }

    [Test]
    public async Task Each_page_comes_once_the_element_it_ends_in_is_done()
    {
        var streamed = Come(Paragraphs());

        await Assert.That(streamed.Pages.Count).IsGreaterThan(4);
        await Assert.That(streamed.Total).IsEqualTo(streamed.Pages.Count);

        // Every page but the last, which the end of the flow finishes, comes as the flow finishes it:
        // a paragraph ends on the page the next begins.
        await Assert.That(streamed.BeforeTheEnd).IsEqualTo(streamed.Pages.Count - 1);
        await Assert.That(string.Join(' ', streamed.FinishedWhenCome.Take(streamed.Pages.Count - 1)))
            .IsEqualTo(string.Join(' ', Enumerable.Range(1, streamed.Pages.Count - 1)));
    }

    [Test]
    public async Task The_pages_are_those_the_whole_flow_lays_out()
    {
        var document = Paragraphs(footer: Band(TextRun("Page "), Field(PageFieldKind.Page)));

        var streamed = Come(document);

        await AssertSamePages(streamed.Pages, Layout(document).Pages);
    }

    // Whatever a document holds, its pages come as the whole flow lays them out: a flow that went back
    // to change a page it had finished would show here. Held to three pages, a document whose bands
    // read the page count is counted and laid out again (CountedPages).
    [Test]
    public async Task Every_word_documents_pages_are_those_of_the_whole_flow()
    {
        var differences = new List<string>();
        var streaming = 0;
        var counted = 0;
        foreach (var directory in ScenarioInputs.Directories(ScenarioFormat.Word))
        {
            var document = new DocumentParser().Parse(ScenarioInputs.InputFile(directory));
            var whole = Layout(document).Pages;
            var streamed = Come(document, held: 3);
            if (streamed.BeforeTheEnd > 0)
            {
                streaming++;
            }

            if (Fragmenter.PagesCounted(document) &&
                whole.Count > 3)
            {
                counted++;
            }

            if (streamed.Pages.Count != whole.Count)
            {
                differences.Add($"{ScenarioInputs.ScenarioName(directory)}: {streamed.Pages.Count} pages, not {whole.Count}");
                continue;
            }

            for (var page = 0; page < whole.Count; page++)
            {
                if (!Signature(streamed.Pages[page]).SequenceEqual(Signature(whole[page])))
                {
                    differences.Add($"{ScenarioInputs.ScenarioName(directory)} page {page + 1}");
                }
            }
        }

        await Assert.That(differences).IsEmpty();

        // Most of them have pages that come before the flow ends, and some are counted first
        await Assert.That(streaming).IsGreaterThan(50);
        await Assert.That(counted).IsGreaterThan(0);
    }

    // Four sections, each footer reading `fields` between "- " and " -", "even - " on an even page:
    // page 1, then a restart at 7, odd, which page 2 is not, so page 2 is the bare filler and 7 is on
    // page 3; a restart at 20; and a continuous section's restart at 40, numbering the page after the
    // one it starts on.
    static ParsedDocument Numbered(Func<IEnumerable<Run>> fields)
    {
        HeaderFooterContent Footer(string name) =>
            Band([TextRun($"{name}- "), .. fields(), TextRun(" -")]);

        PageSettings Section(int? start = null) =>
            new()
            {
                PageNumberStart = start,
                Bands = new()
                {
                    Footer = Footer(""),
                    EvenPageFooter = Footer("even "),
                    EvenAndOddHeaders = true
                }
            };

        static IEnumerable<DocumentElement> Text(string name, int count) =>
            Enumerable.Range(0, count).Select(_ => Para(TextRun($"{name} {_:000}")));

        return new()
        {
            PageSettings = Section(),
            Elements =
            [
                .. Text("one", 5),
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.NextPage,
                    NewSectionSettings = Section(start: 7)
                },
                .. Text("two", 80),
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.NextPage,
                    NewSectionSettings = Section(start: 20)
                },
                .. Text("three", 80),
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.Continuous,
                    NewSectionSettings = Section(start: 40)
                },
                .. Text("four", 80)
            ]
        };
    }

    // The text of every line of the pages, their bands' among them
    static List<string> Lines(IEnumerable<LaidOutPage> pages) =>
    [
        .. pages
            .SelectMany(_ => _.Items.OfType<PlacedLine>())
            .Select(_ => string.Concat(_.Runs.Select(_ => _.Text)))
    ];

    // The number a page shows counts on from the page before, restarts where a section restarts, and
    // counts the bare filler page a restart at the wrong parity leaves (_probe_sect_b): as the whole
    // flow numbers them.
    [Test]
    public async Task Pages_are_numbered_as_the_whole_flow_numbers_them()
    {
        var document = Numbered(() => [Field(PageFieldKind.Page)]);

        var streamed = Come(document);
        var whole = Layout(document).Pages;

        await AssertSamePages(streamed.Pages, whole);
        await Assert.That(streamed.BeforeTheEnd).IsGreaterThan(5);

        // The restarts and the filler are there to be numbered
        var lines = Lines(whole);
        await Assert.That(whole[1].Items.Count).IsEqualTo(0);
        await Assert.That(lines).Contains("- 7 -");
        await Assert.That(lines.Any(_ => _.EndsWith("- 20 -"))).IsTrue();
        await Assert.That(lines.Any(_ => _.EndsWith("- 41 -"))).IsTrue();
    }

    // A header or footer that reads the page count, which only the whole flow knows, has a document of
    // more than HeldPages pages counted by one flow, which lets each page go as it counts it, and laid
    // out again by a second, which hands each page on with the count read: the whole flow's pages,
    // numbered as it numbers them, the count known before the first comes.
    [Test]
    public async Task Pages_whose_bands_read_the_page_count_are_counted_then_laid_out_again()
    {
        var document = Numbered(() => [Field(PageFieldKind.Page), TextRun(" of "), Field(PageFieldKind.NumberOfPages), TextRun(", "), Field(PageFieldKind.SectionPages)]);

        var streamed = Come(document, held: 3);
        var whole = Layout(document).Pages;

        await AssertSamePages(streamed.Pages, whole);
        await Assert.That(streamed.Total).IsEqualTo(whole.Count);
        await Assert.That(streamed.BeforeTheEnd).IsEqualTo(0);

        // Every page but the filler reads the count, and its section's pages: the first section's one,
        // the filler not counted
        var lines = Lines(whole);
        await Assert.That(lines).Contains($"- 1 of {whole.Count}, 1 -");
        await Assert.That(lines.Count(_ => _.Contains($" of {whole.Count}, "))).IsEqualTo(whole.Count - 1);
    }

    // The flow counting the pages goes to the end, but the second stops at the last page the caller
    // reads
    [Test]
    public async Task Pages_counted_are_laid_out_again_only_as_far_as_the_last_page_read()
    {
        var document = Paragraphs(600, footer: Band(Field(PageFieldKind.NumberOfPages)));

        var streamed = Come(document, held: 3, lastPage: 4);
        var whole = Layout(document).Pages;

        await Assert.That(streamed.Total).IsEqualTo(whole.Count);
        await Assert.That(streamed.Pages.Count).IsBetween(4, 5);
        await Assert.That(whole.Count).IsGreaterThan(10);
        await AssertSamePages(streamed.Pages.Take(4).ToList(), whole.Take(4).ToList());

        // The page left in progress where the second flow stops reads the count too
        await Assert.That(Footers(streamed.Pages)).IsEquivalentTo(Enumerable.Repeat($"{whole.Count}", streamed.Pages.Count));
    }

    // What the pages' footers read, where they read only a number
    static List<string> Footers(IEnumerable<LaidOutPage> pages) =>
        [.. Lines(pages).Where(_ => _.All(char.IsDigit))];

    // A range of a document whose footer reads the page count is painted from pages counted to the end
    // of the document, and, past HeldPages, laid out again only as far as the range's last page
    [Test]
    public async Task A_range_of_pages_counted_is_laid_out_again_only_as_far_as_its_last_page()
    {
        var document = Paragraphs(18_000, footer: Band(Field(PageFieldKind.NumberOfPages)));

        var pages = StreamedPages.Pages(document, Measurer(), new(2, 3), null, null, default).ToList();

        var footers = Footers(pages);
        await Assert.That(pages.Count).IsBetween(3, 4);
        await Assert.That(footers.Count).IsEqualTo(pages.Count);
        await Assert.That(int.Parse(footers[0])).IsGreaterThan(500);
    }

    // A sheet's drawings are placed with its rows (PlaceSheetUnderFloatsSteps) from where the floats
    // ahead of it begin, which letting go of the floats of the pages before must not move.
    [Test]
    public async Task A_sheet_under_floats_after_pages_let_go_is_laid_out_as_the_whole_flow_lays_it()
    {
        static FloatingShapeElement Shape(string color) =>
            new()
            {
                WidthPoints = 50,
                HeightPoints = 50,
                FillColorHex = color
            };

        var sheet = new TableElement
        {
            Properties = new()
            {
                IsSheetGrid = true
            },
            Rows = [.. Enumerable.Range(0, 80).Select(_ => Row(false, $"A{_}", $"B{_}"))]
        };
        // The page break finishes the first page, which goes with its float as the break ends, just
        // before the float that leads the sheet: where that float's run begins has to move back by one.
        var document = Paragraphs(
            body:
            [
                Shape("FF0000"),
                .. Enumerable.Range(0, 5).Select(_ => Para(TextRun($"Paragraph {_:000}"))),
                new PageBreakElement(),
                Shape("00FF00"),
                sheet
            ]);

        var whole = Layout(document).Pages;
        var streamed = Come(document);

        await AssertSamePages(streamed.Pages, whole);
        await Assert.That(whole.SelectMany(_ => _.Items).OfType<PlacedClipGroup>().Count()).IsGreaterThan(0);
    }

    // The page a sheet ends on gets its drawings once the sheet is placed, as no row after it finishes
    // that page: a sheet of one page has every drawing there.
    [Test]
    public async Task A_sheets_last_page_has_its_drawings()
    {
        var sheet = new TableElement
        {
            Properties = new()
            {
                IsSheetGrid = true
            },
            Rows = [.. Enumerable.Range(0, 5).Select(_ => Row(false, $"A{_}", $"B{_}"))]
        };
        var document = Paragraphs(
            body:
            [
                .. new[] { "FF0000", "00FF00" }.Select(_ => new FloatingShapeElement
                {
                    WidthPoints = 20,
                    HeightPoints = 20,
                    FillColorHex = _
                }),
                sheet
            ]);

        var whole = Layout(document).Pages;
        var streamed = Come(document);

        await AssertSamePages(streamed.Pages, whole);
        await Assert.That(whole.Count).IsEqualTo(1);
        await Assert.That(whole[0].Items.OfType<PlacedClipGroup>().Count()).IsEqualTo(2);
    }

    // A table's rows are placed one by one, and nothing reaches back to a page a row has left, so a
    // long table's pages come as its rows finish them rather than at its end: a sheet, and the drawings
    // that stand over its rows, with them. A drawing over a page's foot is on both pages, in two pieces.
    [Test]
    [Arguments("table")]
    [Arguments("sheet")]
    [Arguments("sheet under drawings")]
    public async Task A_long_tables_pages_come_as_its_rows_finish_them(string table)
    {
        static FloatingShapeElement Shape(string color, double y) =>
            new()
            {
                WidthPoints = 80,
                HeightPoints = 120,
                VerticalPositionPoints = y,
                FillColorHex = color
            };

        var rows = new TableElement
        {
            Properties = new()
            {
                IsSheetGrid = table != "table"
            },
            Rows = [.. Enumerable.Range(0, 400).Select(_ => Row(false, $"A{_}", $"B{_}"))]
        };
        List<DocumentElement> body = [Para(TextRun("Before")), rows, Para(TextRun("After"))];
        if (table == "sheet under drawings")
        {
            // Every 500 points down the sheet, so some stand over a page's foot
            body.InsertRange(1, Enumerable.Range(0, 12).Select(_ => Shape(_ % 2 == 0 ? "FF0000" : "00FF00", _ * 500)));
        }

        var document = Paragraphs(body: body);

        var streamed = Come(document);
        var whole = Layout(document).Pages;

        await AssertSamePages(streamed.Pages, whole);
        await Assert.That(whole.Count).IsGreaterThan(8);

        // Each page but the last comes once the row after it has started the page that follows
        await Assert.That(streamed.BeforeTheEnd).IsEqualTo(whole.Count - 1);
        await Assert.That(string.Join(' ', streamed.FinishedWhenCome.Take(whole.Count - 1)))
            .IsEqualTo(string.Join(' ', Enumerable.Range(1, whole.Count - 1)));

        if (table == "sheet under drawings")
        {
            var pieces = whole.Select(_ => _.Items.OfType<PlacedClipGroup>().Count()).ToList();
            await Assert.That(pieces.Sum()).IsGreaterThan(12);
        }
    }

    // A workbook's pages, its sheets' drawings among them, come as the whole flow lays them out,
    // counted first where a header or footer reads the page count
    [Test]
    public async Task Every_workbooks_pages_are_those_of_the_whole_flow()
    {
        var differences = new List<string>();
        var drawn = 0;
        foreach (var directory in ScenarioInputs.Directories(ScenarioFormat.Excel))
        {
            var document = new ExcelDocument(ScenarioInputs.InputFile(directory), fontDirectory: fonts).Document;
            var whole = Layout(document).Pages;
            var streamed = Come(document, held: 3);
            if (whole.Any(_ => _.Items.OfType<PlacedClipGroup>().Any()))
            {
                drawn++;
            }

            if (streamed.Pages.Count != whole.Count)
            {
                differences.Add($"{ScenarioInputs.ScenarioName(directory)}: {streamed.Pages.Count} pages, not {whole.Count}");
                continue;
            }

            for (var page = 0; page < whole.Count; page++)
            {
                if (!Signature(streamed.Pages[page]).SequenceEqual(Signature(whole[page])))
                {
                    differences.Add($"{ScenarioInputs.ScenarioName(directory)} page {page + 1}");
                }
            }
        }

        await Assert.That(differences).IsEmpty();
        await Assert.That(drawn).IsGreaterThan(5);
    }

    static ParsedDocument Reading(string reads) =>
        reads switch
        {
            "body page field" => Paragraphs(body: [Para(TextRun("Page "), Field(PageFieldKind.Page)), .. Paragraphs().Elements]),
            "NUMPAGES footer" => Paragraphs(footer: Band(Field(PageFieldKind.NumberOfPages))),
            "SECTIONPAGES footer" => Paragraphs(footer: Band(Field(PageFieldKind.SectionPages))),
            "chapter numbers" => Paragraphs(
                settings: new()
                {
                    ChapterStyle = 1
                }),
            "PAGE footer" => Paragraphs(footer: Band(Field(PageFieldKind.Page))),
            _ => throw new ArgumentException(reads)
        };

    // What only the whole flow knows has every page wait for it, the page count too within HeldPages
    // (past them, Pages_whose_bands_read_the_page_count_are_counted_then_laid_out_again)
    [Test]
    [Arguments("body page field", false)]
    [Arguments("NUMPAGES footer", false)]
    [Arguments("SECTIONPAGES footer", false)]
    [Arguments("chapter numbers", false)]
    [Arguments("PAGE footer", true)]
    public async Task Pages_come_before_the_end_unless_they_read_what_only_the_whole_flow_knows(string reads, bool streams)
    {
        var document = Reading(reads);

        var streamed = Come(document);

        await Assert.That(Fragmenter.PagesStream(document)).IsEqualTo(streams);
        await Assert.That(streamed.Pages.Count).IsGreaterThan(4);
        await Assert.That(streamed.BeforeTheEnd > 0).IsEqualTo(streams);
        await AssertSamePages(streamed.Pages, Layout(document).Pages);
    }

    // Read for their bodies alone, as the page texts and bookmark pages are, the pages wait only for a
    // page field in the body: what the headers and footers read holds nothing back
    [Test]
    [Arguments("body page field", false)]
    [Arguments("NUMPAGES footer", true)]
    [Arguments("SECTIONPAGES footer", true)]
    [Arguments("chapter numbers", true)]
    public async Task Pages_read_for_their_bodies_come_before_the_end_unless_a_body_field_reads_a_page(string reads, bool streams)
    {
        var document = Reading(reads);

        var streamed = Come(document, bands: false);

        await Assert.That(streamed.Pages.Count).IsEqualTo(Layout(document).Pages.Count);
        await Assert.That(streamed.Pages.Count).IsGreaterThan(4);
        await Assert.That(streamed.BeforeTheEnd > 0).IsEqualTo(streams);
    }

    // The page texts and bookmark pages are read off pages read for their bodies alone
    [Test]
    public async Task The_pages_the_text_is_read_off_come_as_they_are_finished_whatever_the_bands_read()
    {
        var document = Reading("NUMPAGES footer");
        using var fontResolver = LayoutFonts.CreateResolver(fonts, null);
        var finished = 0;

        var finishedWhenCome = DocumentConverter.Pages(document, new(), fontResolver, _ => finished = _)
            .Select(_ => finished)
            .ToList();

        await Assert.That(finishedWhenCome.Count).IsGreaterThan(4);
        await Assert.That(finishedWhenCome[0]).IsEqualTo(1);
    }

    // A page handed on is held by nothing of the flow's, its floats included: a long document is not
    // kept laid out whole.
    [Test]
    public async Task A_page_handed_on_is_let_go()
    {
        var document = Paragraphs(
            body:
            [
                new FloatingShapeElement
                {
                    WidthPoints = 50,
                    HeightPoints = 50,
                    FillColorHex = "FF0000"
                },
                .. Paragraphs().Elements
            ]);

        var (alive, items) = FirstPageAliveFourPagesOn(document);

        await Assert.That(items).IsGreaterThan(1);
        await Assert.That(alive).IsFalse();
    }

    // Where a footer reads the page count, a document of more than HeldPages pages is not kept laid
    // out whole either: the flow that counts them lets each go, and the second hands each on. One within
    // HeldPages is held whole, as Layout holds it.
    [Test]
    [Arguments(3, false)]
    [Arguments(null, true)]
    public async Task A_page_whose_footer_reads_the_page_count_is_let_go_past_HeldPages(int? held, bool kept)
    {
        var document = Reading("NUMPAGES footer");

        var (alive, items) = FirstPageAliveFourPagesOn(document, held);

        await Assert.That(items).IsGreaterThan(1);
        await Assert.That(alive).IsEqualTo(kept);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    static (bool Alive, int Items) FirstPageAliveFourPagesOn(ParsedDocument document, int? held = null)
    {
        using var pages = FragmenterOf(document, Measurer(), held).Pages(document).GetEnumerator();
        pages.MoveNext();
        var first = Weak(pages);
        for (var page = 0; page < 4; page++)
        {
            pages.MoveNext();
        }

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        var alive = first.Any(_ => _.IsAlive);
        GC.KeepAlive(pages);
        return (alive, first.Count - 1);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    static List<WeakReference> Weak(IEnumerator<LaidOutPage> pages) =>
    [
        new(pages.Current),
        .. pages.Current.Items.Select(_ => new WeakReference(_))
    ];

    // What the measurer kept of a page's paragraphs goes with the page: as the page is handed on, and,
    // where a footer reads the page count, as the flow that counts the pages lets it go
    [Test]
    [Arguments(null)]
    [Arguments("NUMPAGES footer")]
    public async Task The_measurer_forgets_the_paragraphs_of_pages_handed_on(string? footer)
    {
        var document = Paragraphs(600, footer: footer == null ? null : Band(Field(PageFieldKind.NumberOfPages)));
        var measurer = Measurer();
        var most = 0;
        void Sample() =>
            most = Math.Max(most, measurer.WrapCount);

        foreach (var _ in FragmenterOf(document, measurer, held: 1).Pages(document, _ => Sample()))
        {
            Sample();
        }

        var whole = Measurer();
        new Fragmenter(whole, document.Compatibility).Layout(document.Elements, document.PageSettings);

        await Assert.That(whole.WrapCount).IsGreaterThanOrEqualTo(600);
        await Assert.That(most).IsLessThan(100);
    }

    // Painted as they come, the images are those painted from the whole layout: every page, a range of
    // them, and a page drawn with its comments, on one thread or several.
    [Test]
    [MatrixDataSource]
    public async Task The_images_are_those_of_the_whole_layout(
        [Matrix("skia", "imagesharp")] string export,
        [Matrix(1, 3)] int parallelism,
        [Matrix("whole", "range", "comments")] string drawn)
    {
        var input = drawn == "comments" ? "word/comments/01/input.docx" : "word/business-plans/12/input.docx";
        var document = new DocumentParser().Parse(ProjectFiles.ProjectDirectory + "Inputs" + input);
        var options = new ImageExportOptions
        {
            FontDirectory = fonts,
            Dpi = 20,
            DeterministicRendering = true,
            MaxDegreeOfParallelism = parallelism,
            Pages = drawn == "range" ? new PageRange(3, 7) : null,
            ShowComments = drawn == "comments"
        };
        await Assert.That(StreamedPages.Applies(document, options)).IsTrue();

        var streamed = Images(export, document, options, laidOut: false);
        var whole = Images(export, document, options, laidOut: true);

        await Assert.That(streamed.Count).IsEqualTo(whole.Count);
        await Assert.That(streamed.Count).IsGreaterThan(0);
        for (var page = 0; page < whole.Count; page++)
        {
            await Assert.That(streamed[page].SequenceEqual(whole[page])).IsTrue();
        }
    }

    static List<byte[]> Images(string export, ParsedDocument document, ImageExportOptions options, bool laidOut)
    {
        var images = new List<byte[]>();
        void Page(Action<Stream> write)
        {
            using var stream = new MemoryStream();
            write(stream);
            images.Add(stream.ToArray());
        }

        var count = (export, laidOut) switch
        {
            ("skia", false) => SkiaDocumentConverter.RenderPagesCounted(document, options, Page),
            ("skia", true) => SkiaDocumentConverter.RenderLaidOut(document, options, Page),
            ("imagesharp", false) => ImageSharpDocumentConverter.RenderPagesCounted(document, options, Page),
            _ => ImageSharpDocumentConverter.RenderLaidOut(document, options, Page)
        };
        if (count != images.Count)
        {
            throw new InvalidOperationException($"{count} pages counted, {images.Count} painted");
        }

        return images;
    }

    // Drawn as they come, the PDF is the one drawn from the whole layout: every page, a range of them,
    // pages drawn with their comments, a workbook and a document laid out whole as their footers read
    // the page count, and a range in a section whose left margin is not the first page's, which a
    // change bar is still drawn half of in from the page's edge, as on the first page
    // (PdfPainter.NewContext).
    [Test]
    [Arguments("whole")]
    [Arguments("range")]
    [Arguments("comments")]
    [Arguments("workbook")]
    [Arguments("page count")]
    [Arguments("change bar")]
    public async Task The_pdf_is_that_of_the_whole_layout(string drawn)
    {
        var input = ProjectFiles.ProjectDirectory + "Inputs";
        var revised = Para(TextRun("Revised"));
        revised.PropertiesRevised = true;
        var document = drawn switch
        {
            "comments" => new DocumentParser().Parse(input + "word/comments/01/input.docx"),
            "workbook" => new ExcelDocument(input + "excel/personal-budget/input.xlsx", fontDirectory: fonts).Document,
            "page count" => Paragraphs(footer: Band(Field(PageFieldKind.NumberOfPages))),
            "change bar" => Paragraphs(
                body:
                [
                    Para(TextRun("First")),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.NextPage,
                        NewSectionSettings = new()
                        {
                            MarginLeft = 216
                        }
                    },
                    revised
                ]),
            _ => new DocumentParser().Parse(input + "word/business-plans/12/input.docx")
        };
        var options = new PdfExportOptions
        {
            FontDirectory = fonts,
            Pages = drawn switch
            {
                "range" => new PageRange(3, 7),
                "page count" => new PageRange(2, 4),
                "change bar" => new PageRange(2, 2),
                _ => null
            },
            ShowComments = drawn == "comments"
        };

        var streamed = PdfRenderer.Render(document, options);
        var whole = WholePdf(document, options);

        await Assert.That(streamed.Length).IsGreaterThan(0);
        await Assert.That(streamed.SequenceEqual(whole)).IsTrue();
    }

    // The PDF as it was drawn before its pages streamed: the document laid out whole, the context made
    // for its first page, then the range's pages drawn.
    static byte[] WholePdf(ParsedDocument document, PdfExportOptions options)
    {
        using var fontResolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        var measurer = new CanonicalParagraphMeasurer(LayoutFonts.ToDelegate(fontResolver), options.FontWidthScale, document.Compatibility, LayoutFonts.Covers(fontResolver));
        var laidOut = new Fragmenter(measurer, document.Compatibility)
            .Layout(
                document.Elements,
                document.PageSettings,
                document.Header,
                document.Footer,
                document.FirstPageHeader,
                document.FirstPageFooter,
                document.EvenPageHeader,
                document.EvenPageFooter,
                DocumentNotes.From(document),
                document.Bookmarks)
            .WithComments(document, measurer, options.ShowComments);
        using var context = PdfPainter.NewContext(laidOut, document.Compatibility, options.FontWidthScale, options.FontFallback, options.FontDirectory);
        PdfPainter.Paint(laidOut.Restrict(options.Pages), context, options.RasterizeWordArt, options.OnWarning);
        return context.Document.Finish();
    }

    // A page that grows to its content, or one too large for the pixel budget, has its size or its
    // resolution settled by the whole layout
    [Test]
    [Arguments("fits", true)]
    [Arguments("grows to its content", false)]
    [Arguments("a later section too large", false)]
    public async Task Pages_are_painted_as_they_come_unless_the_whole_layout_settles_them(string pages, bool applies)
    {
        var document = pages switch
        {
            "fits" => Paragraphs(),
            "grows to its content" => Paragraphs(
                settings: new()
                {
                    FitHeightToContent = true
                }),
            _ => Paragraphs(
                body:
                [
                    Para(TextRun("Small")),
                    new SectionBreakElement
                    {
                        BreakType = SectionBreakType.NextPage,
                        NewSectionSettings = new()
                        {
                            WidthPoints = 5000,
                            HeightPoints = 5000
                        }
                    },
                    Para(TextRun("Large"))
                ])
        };

        await Assert.That(StreamedPages.Applies(document, new() { Dpi = 150 })).IsEqualTo(applies);
    }
}
