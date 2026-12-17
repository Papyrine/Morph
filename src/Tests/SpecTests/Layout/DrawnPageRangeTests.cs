/// <summary>
/// The PDF and image exports' <c>Pages</c> lay the document out only as far as the range's last page
/// (<see cref="Fragmenter.LastPageDrawn"/>), so the first pages of a long document come without laying
/// out the rest, and are the pages the whole document draws. A header or footer that reads the page
/// total, or its section's pages, shows a number only the whole flow knows, so a document with one is
/// laid out whole.
/// </summary>
public class DrawnPageRangeTests
{
    static ParsedDocument Paragraphs(HeaderFooterContent? footer = null) =>
        new()
        {
            PageSettings = new(),
            Elements = [.. Enumerable.Range(0, 300).Select(_ => Para(TextRun($"Paragraph {_:000}")))],
            Footer = footer
        };

    static HeaderFooterContent Band(params DocumentElement[] elements) =>
        new()
        {
            Elements = elements
        };

    static Run Field(PageFieldKind kind) =>
        new()
        {
            Text = "1",
            Properties = new(),
            PageField = kind
        };

    // "Page 1 of 9", as a footer commonly reads
    static HeaderFooterContent PageOf() =>
        Band(Para(TextRun("Page "), Field(PageFieldKind.Page), TextRun(" of "), Field(PageFieldKind.NumberOfPages)));

    // The pages an export laid out, as it told its progress, and the pages it drew
    static (int LaidOut, int Drawn) Export(string export, ParsedDocument document, PageRange? pages)
    {
        var laidOut = 0;
        var drawn = 0;
        void Progress(ExportProgress progress)
        {
            if (progress.Stage == ExportStage.Layout)
            {
                laidOut = progress.Page;
            }
            else
            {
                drawn = progress.Page;
            }
        }

        switch (export)
        {
            case "pdf":
                PdfRenderer.Render(
                    document,
                    new()
                    {
                        Pages = pages,
                        OnProgress = Progress
                    });
                break;
            case "skia":
                SkiaDocumentConverter.RenderPagesCounted(document, ImageOptions(pages, Progress), _ => _(Stream.Null));
                break;
            case "imagesharp":
                ImageSharpDocumentConverter.RenderPagesCounted(document, ImageOptions(pages, Progress), _ => _(Stream.Null));
                break;
            default:
                throw new ArgumentException(export);
        }

        return (laidOut, drawn);
    }

    static ImageExportOptions ImageOptions(PageRange? pages, Action<ExportProgress>? progress = null) =>
        new()
        {
            Dpi = 30,
            Pages = pages,
            OnProgress = progress,
            DeterministicRendering = true,
            MaxDegreeOfParallelism = 1
        };

    [Test]
    [Arguments("pdf")]
    [Arguments("skia")]
    [Arguments("imagesharp")]
    public async Task A_range_is_laid_out_only_as_far_as_its_last_page(string export)
    {
        var whole = Export(export, Paragraphs(), null);
        await Assert.That(whole.LaidOut).IsGreaterThan(4);

        var range = Export(export, Paragraphs(), new(1, 2));

        // The two pages, and the one in progress when the second was finished
        await Assert.That(range.LaidOut).IsEqualTo(3);
        await Assert.That(range.Drawn).IsEqualTo(2);
    }

    [Test]
    [Arguments("pdf")]
    [Arguments("skia")]
    [Arguments("imagesharp")]
    public async Task A_footer_reading_the_page_total_lays_every_page_out(string export)
    {
        var whole = Export(export, Paragraphs(PageOf()), null);

        var range = Export(export, Paragraphs(PageOf()), new(1, 2));

        await Assert.That(range.LaidOut).IsEqualTo(whole.LaidOut);
        await Assert.That(range.Drawn).IsEqualTo(2);
    }

    // Drawn from a layout that stopped, and from one that did not: the footer's total is the
    // document's either way.
    [Test]
    [Arguments("skia", false)]
    [Arguments("skia", true)]
    [Arguments("imagesharp", false)]
    [Arguments("imagesharp", true)]
    public async Task A_ranges_pages_are_those_the_whole_document_draws(string export, bool pageOfFooter)
    {
        var document = Paragraphs(pageOfFooter ? PageOf() : Band(Para(TextRun("Page "), Field(PageFieldKind.Page))));

        var whole = Images(export, document, null);
        var range = Images(export, document, new(2, 3));

        await Assert.That(whole.Count).IsGreaterThan(4);
        await Assert.That(range.Count).IsEqualTo(2);
        await Assert.That(range[0].SequenceEqual(whole[1])).IsTrue();
        await Assert.That(range[1].SequenceEqual(whole[2])).IsTrue();
    }

    static List<byte[]> Images(string export, ParsedDocument document, PageRange? pages)
    {
        var images = new List<byte[]>();
        void Page(Action<Stream> write)
        {
            using var stream = new MemoryStream();
            write(stream);
            images.Add(stream.ToArray());
        }

        if (export == "skia")
        {
            SkiaDocumentConverter.RenderPagesCounted(document, ImageOptions(pages), Page);
        }
        else
        {
            ImageSharpDocumentConverter.RenderPagesCounted(document, ImageOptions(pages), Page);
        }

        return images;
    }

    [Test]
    public async Task With_no_range_the_document_is_laid_out_whole() =>
        await Assert.That(Fragmenter.LastPageDrawn(Paragraphs(), null)).IsNull();

    [Test]
    public async Task With_no_header_or_footer_the_layout_stops_at_the_ranges_last_page() =>
        await Assert.That(Fragmenter.LastPageDrawn(Paragraphs(), new(2, 3))).IsEqualTo(3);

    // The page number is the page's own, which a page laid out knows
    [Test]
    public async Task A_footer_reading_the_page_number_stops_at_the_ranges_last_page() =>
        await Assert.That(Fragmenter.LastPageDrawn(Paragraphs(Band(Para(Field(PageFieldKind.Page)))), new(2, 3))).IsEqualTo(3);

    [Test]
    [Arguments("NUMPAGES")]
    [Arguments("SECTIONPAGES")]
    public async Task A_footer_reading_a_page_count_lays_out_whole(string field)
    {
        var kind = field == "NUMPAGES" ? PageFieldKind.NumberOfPages : PageFieldKind.SectionPages;

        await Assert.That(Fragmenter.LastPageDrawn(Paragraphs(Band(Para(Field(kind)))), new(2, 3))).IsNull();
    }

    // A footer table's cells, as business-plans/10's footer holds its page numbers
    [Test]
    public async Task A_page_count_in_a_footers_table_lays_out_whole()
    {
        var table = new TableElement
        {
            Rows =
            [
                new()
                {
                    Cells =
                    [
                        new()
                        {
                            Content = [Para(Field(PageFieldKind.NumberOfPages))]
                        }
                    ]
                }
            ]
        };

        await Assert.That(Fragmenter.LastPageDrawn(Paragraphs(Band(table)), new(2, 3))).IsNull();
    }

    // Each header and footer, of the document, of its first section and of a section after it
    [Test]
    [MatrixDataSource]
    public async Task A_page_count_in_any_header_or_footer_lays_out_whole(
        [Matrix("header", "footer", "first-page-header", "first-page-footer", "even-page-header", "even-page-footer")] string band,
        [Matrix("document", "first-section", "later-section")] string owner)
    {
        HeaderFooterContent? Is(string name)
        {
            if (name == band)
            {
                return Band(Para(Field(PageFieldKind.NumberOfPages)));
            }

            return null;
        }

        var bands = new SectionBands
        {
            Header = Is("header"),
            Footer = Is("footer"),
            FirstPageHeader = Is("first-page-header"),
            FirstPageFooter = Is("first-page-footer"),
            EvenPageHeader = Is("even-page-header"),
            EvenPageFooter = Is("even-page-footer")
        };
        var onDocument = owner == "document";
        var document = new ParsedDocument
        {
            PageSettings = new()
            {
                Bands = owner == "first-section" ? bands : null
            },
            Elements =
            [
                .. Paragraphs().Elements,
                new SectionBreakElement
                {
                    BreakType = SectionBreakType.NextPage,
                    NewSectionSettings = new()
                    {
                        Bands = owner == "later-section" ? bands : null
                    }
                },
                Para(TextRun("The second section"))
            ],
            Header = onDocument ? bands.Header : null,
            Footer = onDocument ? bands.Footer : null,
            FirstPageHeader = onDocument ? bands.FirstPageHeader : null,
            FirstPageFooter = onDocument ? bands.FirstPageFooter : null,
            EvenPageHeader = onDocument ? bands.EvenPageHeader : null,
            EvenPageFooter = onDocument ? bands.EvenPageFooter : null
        };

        await Assert.That(Fragmenter.LastPageDrawn(document, new(2, 3))).IsNull();
    }
}
