/// <summary>
/// Flows a document's block content into pages once, backend-independently: the only layout path for
/// every rendered output (<c>docs/layout-engine.md</c>). A paragraph too tall for the space left splits at
/// a line boundary; a table flows row by row, repeating <c>w:tblHeader</c> rows after each break. Content
/// fills column 0 to the bottom, then column 1, and the last column overflowing starts a new page. It
/// applies the measured height rules of <c>src/page_counts.md</c>: max-collapse paragraph spacing,
/// space-before dropped at an automatically broken region top, and the empty-paragraph mark line.
///
/// <para>A line is placed while its baseline clears the bottom margin, so the last line's descent may
/// encroach the margin as Word's does. Wrapping floats carve their exclusions out of the measure
/// (<c>WrapObstacles</c>).</para>
///
/// <para>Columns are equal-width within a section. A next-page or even/odd break starts the next section
/// on a fresh page with its own geometry (even/odd adding a parity filler); a continuous break switching
/// column count flows the new columns from the break point. A multi-column section ended by the document
/// or a page-starting break is newspaper-flowed (three_columns: items 1-14 / 15-29 / 30); one ended by a
/// continuous break has its last page's columns balanced, as Word does (_probe_balance). Balancing is
/// greedy against the average height, and a region carrying a table, shading or a border is not
/// balanced.</para>
///
/// <para>Widow/orphan control, keep-lines and keep-with-next are placement rules; see
/// <c>KeepsWithNext</c> for the Word-probed keep model.</para>
/// </summary>
sealed class Fragmenter(CanonicalParagraphMeasurer measurer, CompatibilitySettings? compatibility = null)
{
    /// <summary>
    /// The most pages <see cref="Pages"/> holds laid out for a document whose headers or footers read
    /// the page count, which only the whole flow knows: one of more is laid out twice, to count its
    /// pages and then to hand them on, rather than held whole.
    /// </summary>
    public int HeldPages { get; init; } = 500;

    public LaidOutDocument Layout(
        IReadOnlyList<DocumentElement> elements,
        PageSettings page,
        HeaderFooterContent? header = null,
        HeaderFooterContent? footer = null,
        HeaderFooterContent? firstPageHeader = null,
        HeaderFooterContent? firstPageFooter = null,
        HeaderFooterContent? evenPageHeader = null,
        HeaderFooterContent? evenPageFooter = null,
        DocumentNotes? notes = null,
        IReadOnlyList<Bookmark>? bookmarks = null,
        Action<int>? onPage = null,
        int? lastPage = null,
        Cancel cancel = default)
    {
        // A cancel is heard between the steps, each an element or a table row: the layout of a long
        // document is most of its conversion, so it is not left to run to its end first.
        LaidOutDocument? laidOut = null;
        foreach (var step in Steps(elements, page, header, footer, firstPageHeader, firstPageFooter, evenPageHeader, evenPageFooter, notes, bookmarks, onPage, lastPage))
        {
            cancel.ThrowIfCancellationRequested();
            laidOut = step;
        }

        return laidOut!;
    }

    /// <summary>
    /// The lastPage (<see cref="Steps"/>) of an export that draws <paramref name="range"/> of the
    /// document's pages, headers and footers with them: the range's last page, or null to lay the
    /// document out whole when a header or footer reads the page total (NUMPAGES) or its section's pages
    /// (SECTIONPAGES), which the pages of the range show and only the whole flow knows. The HTML export
    /// writes its own page numbers, so it stops at the range's last page whatever the bands read.
    /// </summary>
    public static int? LastPageDrawn(ParsedDocument document, PageRange? range)
    {
        if (range is not { } pages ||
            BandsReadPageCount(document))
        {
            return null;
        }

        return pages.End;
    }

    // Whether a header or footer of any section reads the page total (NUMPAGES) or its section's
    // pages (SECTIONPAGES)
    static bool BandsReadPageCount(ParsedDocument document) =>
        AllBands(document).Any(_ => Flow.ReadsPageCount(_.Elements));

    // Every header and footer of every section
    static IEnumerable<HeaderFooterContent> AllBands(ParsedDocument document)
    {
        IEnumerable<HeaderFooterContent?> bands =
        [
            document.Header,
            document.Footer,
            document.FirstPageHeader,
            document.FirstPageFooter,
            document.EvenPageHeader,
            document.EvenPageFooter
        ];
        var sections = Sections(document)
            .Select(_ => _.Bands)
            .OfType<SectionBands>();
        foreach (var section in sections)
        {
            bands = bands.Concat(
            [
                section.Header,
                section.Footer,
                section.FirstPageHeader,
                section.FirstPageFooter,
                section.EvenPageHeader,
                section.EvenPageFooter
            ]);
        }

        return bands.OfType<HeaderFooterContent>();
    }

    /// <summary>
    /// The settings of each of the document's sections, the first's first: every page is laid out to
    /// one of them.
    /// </summary>
    public static IEnumerable<PageSettings> Sections(ParsedDocument document) =>
        document.Elements
            .OfType<SectionBreakElement>()
            .Select(_ => _.NewSectionSettings)
            .OfType<PageSettings>()
            .Prepend(document.PageSettings);

    /// <summary>
    /// The document's pages, each handed on as soon as nothing can change it any more, for an export
    /// that draws a page and lets it go: a long document is then never held laid out whole. A page is
    /// final once the flow has finished it and moved on: past the element it ended in, or for a table,
    /// to the next row, as nothing reaches back further than an element's own pages and no row to a page
    /// before its own (Flow.PlaceSheetUnderFloatsSteps hangs a sheet's drawings on each page as the
    /// grid finishes it). A long table, a sheet's grid among them, is so let go of a page at a time.
    /// Where a page cannot be final until every page is (<see cref="PagesStream"/>), they all come once
    /// the flow ends, as <see cref="Layout"/> lays them out, but for a header or footer that reads the
    /// page count: past <see cref="HeldPages"/> pages, that document is laid out once to count its pages
    /// and again to hand each on (CountedPages). Whichever way they come they are the same pages.
    ///
    /// <para>The measurer forgets what it measured as the pages it measured it for go
    /// (<see cref="CanonicalParagraphMeasurer.Forget"/>), so it is best one of the export's own, not one
    /// that remembers a document between edits (MeasureMemory).</para>
    ///
    /// <para>onPage and lastPage are <see cref="Layout"/>'s, but that a layout counting the pages goes
    /// past lastPage to the end, and its second does not report its pages again. onLaidOut is told how
    /// many pages there are once the flow ends, before the last of them come. Where bands is false the
    /// caller reads the pages' bodies alone: what the headers and footers read holds nothing back, and
    /// they read neither the page count nor a chapter.</para>
    /// </summary>
    public IEnumerable<LaidOutPage> Pages(
        ParsedDocument document,
        Action<int>? onPage = null,
        int? lastPage = null,
        Action<int>? onLaidOut = null,
        Cancel cancel = default,
        bool bands = true)
    {
        if (bands &&
            PagesCounted(document))
        {
            return CountedPages(document, onPage, lastPage, onLaidOut, cancel);
        }

        if (Flow.HasPageField(document.Elements) ||
            (bands && Sections(document).Any(_ => _.ChapterStyle != null)))
        {
            return Whole(document, onPage, lastPage, onLaidOut, cancel);
        }

        return Streamed(document, onPage, lastPage, onLaidOut, null, cancel);
    }

    /// <summary>
    /// Whether <see cref="Pages"/> has a flow count the document's pages before another hands them on:
    /// where a header or footer reads the page count, and nothing else has the pages wait for the whole
    /// flow (<see cref="PagesStream"/>).
    /// </summary>
    public static bool PagesCounted(ParsedDocument document) =>
        BandsReadPageCount(document) &&
        !Flow.HasPageField(document.Elements) &&
        Sections(document).All(_ => _.ChapterStyle == null);

    // The pages of the document laid out whole, once the layout ends
    IEnumerable<LaidOutPage> Whole(ParsedDocument document, Action<int>? onPage, int? lastPage, Action<int>? onLaidOut, Cancel cancel)
    {
        var laidOut = Layout(
            document.Elements,
            document.PageSettings,
            document.Header,
            document.Footer,
            document.FirstPageHeader,
            document.FirstPageFooter,
            document.EvenPageHeader,
            document.EvenPageFooter,
            DocumentNotes.From(document),
            document.Bookmarks,
            onPage,
            lastPage,
            cancel);
        onLaidOut?.Invoke(laidOut.Pages.Count);
        foreach (var page in laidOut.Pages)
        {
            yield return page;
        }
    }

    // The pages of a document whose headers or footers read the page count, which only the whole flow
    // knows. One flow counts the pages, and past HeldPages it lets each go as it finishes it
    // (Flow.CountPast), as a streamed flow does once it has handed the page on. A second then lays the
    // document out again and hands each page on as it finishes it, numbered as the first counted them
    // (Flow.Numbering). A band is measured with its fields' text as parsed (BandHeight), not with what
    // they come to read, so the second comes to the same pages. That is twice the layout, and never the
    // document held laid out whole. A document that ends within HeldPages pages was held, and comes
    // from its one flow, as Layout lays it out. The flow counting goes to the end, past lastPage; the
    // second stops there.
    IEnumerable<LaidOutPage> CountedPages(ParsedDocument document, Action<int>? onPage, int? lastPage, Action<int>? onLaidOut, Cancel cancel)
    {
        var (held, numbering) = Count(document, onPage, cancel);
        if (held != null)
        {
            onLaidOut?.Invoke(held.Pages.Count);
            foreach (var page in held.Pages)
            {
                yield return page;
            }

            yield break;
        }

        onLaidOut?.Invoke(numbering.Length);
        foreach (var page in Streamed(document, null, lastPage, null, numbering, cancel))
        {
            yield return page;
        }
    }

    // The first flow of CountedPages: the document laid out whole where it ended within HeldPages, and
    // otherwise what each of its pages reads, the pages themselves let go as it went
    (LaidOutDocument? Held, Flow.PageNumbering[] Numbering) Count(ParsedDocument document, Action<int>? onPage, Cancel cancel)
    {
        var counting = DocumentFlow(document, onPage, countPast: HeldPages);
        LaidOutDocument? laidOut = null;
        var forgotten = 0;
        foreach (var step in counting.Run(document.Elements))
        {
            cancel.ThrowIfCancellationRequested();

            // What the measurer kept of the paragraphs on the pages let go goes with them, as for the
            // pages a streamed flow hands on.
            if (counting.Released > forgotten)
            {
                forgotten = counting.Released;
                measurer.Forget();
            }

            laidOut = step;
        }

        if (counting.Released == 0)
        {
            return (laidOut, []);
        }

        return (null, counting.PageNumbers());
    }

    // The pages of a flow that hands each on as soon as it has finished it (Flow.OnPageReady), numbered
    // as `numbering` has them where an earlier flow counted them, and otherwise without the page count.
    IEnumerable<LaidOutPage> Streamed(ParsedDocument document, Action<int>? onPage, int? lastPage, Action<int>? onLaidOut, Flow.PageNumbering[]? numbering, Cancel cancel)
    {
        var ready = new Queue<LaidOutPage>();
        var flow = DocumentFlow(document, onPage, lastPage, ready.Enqueue, numbering: numbering);
        foreach (var step in flow.Run(document.Elements))
        {
            cancel.ThrowIfCancellationRequested();
            if (ready.Count > 0)
            {
                while (ready.TryDequeue(out var page))
                {
                    yield return page;
                }

                // What the measurer kept of the paragraphs on them goes with them: kept, it would be
                // every paragraph of the document by its end.
                measurer.Forget();
            }

            if (step == null)
            {
                continue;
            }

            onLaidOut?.Invoke(flow.PageCount);
            foreach (var page in step.Pages)
            {
                yield return page;
            }
        }
    }

    // A flow of the document, with its own headers, footers and notes
    Flow DocumentFlow(
        ParsedDocument document,
        Action<int>? onPage = null,
        int? lastPage = null,
        Action<LaidOutPage>? onPageReady = null,
        int? countPast = null,
        Flow.PageNumbering[]? numbering = null) =>
        new(
            measurer,
            compatibility ?? new(),
            document.PageSettings,
            document.Header,
            document.Footer,
            document.FirstPageHeader,
            document.FirstPageFooter,
            document.EvenPageHeader,
            document.EvenPageFooter,
            DocumentNotes.From(document))
        {
            OnPage = onPage,
            LastPage = lastPage,
            OnPageReady = onPageReady,
            CountPast = countPast,
            Numbering = numbering
        };

    /// <summary>
    /// Whether a page of the document is final once the flow is done with it (<see cref="Pages"/>).
    /// Not when a field in the body reads a page number, which lays the document out a second time
    /// (<see cref="Steps"/>); nor when a header or footer reads the page count, which only the last
    /// page knows; nor when a section numbers its pages by chapter, as a page before the first
    /// chapter heading reads that heading's number, wherever it falls (Flow.ChapterOn).
    /// </summary>
    public static bool PagesStream(ParsedDocument document) =>
        !Flow.HasPageField(document.Elements) &&
        !BandsReadPageCount(document) &&
        Sections(document).All(_ => _.ChapterStyle == null);

    /// <summary>
    /// <see cref="Layout"/> as steps, for a caller that shares its thread and can leave the work between
    /// them: null after each element and each row of a table, and the laid-out document last. There is
    /// one flow, so however the steps are taken they come to the same pages.
    ///
    /// <para>lastPage is the last page a caller reads that needs only the start of the document: the
    /// flow stops at the first element after that page is finished, so the pages up to it are those of
    /// the whole flow, and what follows is left out. A field in the body that reads a page number
    /// (PAGE, NUMPAGES, PAGEREF) is read off the whole flow, so a body holding one is laid out
    /// whole.</para>
    /// </summary>
    public IEnumerable<LaidOutDocument?> Steps(
        IReadOnlyList<DocumentElement> elements,
        PageSettings page,
        HeaderFooterContent? header,
        HeaderFooterContent? footer,
        HeaderFooterContent? firstPageHeader,
        HeaderFooterContent? firstPageFooter,
        HeaderFooterContent? evenPageHeader,
        HeaderFooterContent? evenPageFooter,
        DocumentNotes? notes,
        IReadOnlyList<Bookmark>? bookmarks,
        Action<int>? onPage,
        int? lastPage = null)
    {
        // onPage hears the number of each page as the flow finishes it, for a host showing progress.
        // A body page field lays the document out twice; the second pass stays quiet until it passes
        // the first's count, so the number a host shows never runs backwards.
        var reached = 0;
        var report = onPage == null
            ? null
            : new Action<int>(_ =>
            {
                if (_ > reached)
                {
                    reached = _;
                    onPage(_);
                }
            });
        var flow = new Flow(
            measurer,
            compatibility ?? new(),
            page, header,
            footer, firstPageHeader,
            firstPageFooter,
            evenPageHeader,
            evenPageFooter,
            notes)
        {
            OnPage = report,
            // A page field in the body is read off the whole flow (below).
            LastPage = lastPage != null && !Flow.HasPageField(elements) ? lastPage : null
        };
        LaidOutDocument? laidOut = null;
        foreach (var step in flow.Run(elements))
        {
            laidOut = step;
            if (step == null)
            {
                yield return null;
            }
        }

        // A PAGE, NUMPAGES or SECTIONPAGES field in the body reads the page it lands on, which only the
        // layout knows: the document is laid out once to learn it, and again with the fields read.
        // Kept as the parser cached them, every one read the number Word last saved (_probe_chapter's
        // eleven body fields all read "9").
        if (!Flow.HasPageField(elements) ||
            flow.BodyPageFieldTexts(elements, bookmarks) is not {Count: > 0} texts)
        {
            yield return laidOut;
            yield break;
        }

        // Where every field already reads what this layout would have it read, as in a file whose
        // numbers were right when it was saved and still are, the second layout would be of the same
        // text and come to the same pages: the first is the answer.
        if (texts.All(_ => _.Value == _.Key.Text))
        {
            yield return laidOut;
            yield break;
        }

        var second = new Flow(
            measurer,
            compatibility ?? new(),
            page,
            header,
            footer,
            firstPageHeader,
            firstPageFooter,
            evenPageHeader,
            evenPageFooter,
            notes)
        {
            OnPage = report
        };
        foreach (var step in second.Run(Flow.MapPageFields(elements, _ => texts.TryGetValue(_, out var value) ? _.WithText(value) : _)))
        {
            yield return step;
        }
    }

    // The numbered headings at `level` (paragraphs in the style "Heading N") the pages hold, in the
    // order they stand, each with the index of its page: the chapters page numbers count by
    // (PageSettings.ChapterStyle).
    static List<(int Page, string? Number, ParagraphElement? Paragraph)> ChapterHeadings(IEnumerable<IReadOnlyList<PlacedItem>> pages, int level)
    {
        var style = $"Heading{level}";
        var result = new List<(int Page, string? Number, ParagraphElement? Paragraph)>();
        var seen = new HashSet<ParagraphElement>();
        var pageIndex = 0;
        foreach (var items in pages)
        {
            foreach (var line in DocumentConverter.Lines(items))
            {
                if (line.Paragraph is {Properties: {ResolvedStyleId: { } id, Numbering.LevelNumber: { } number}} paragraph &&
                    id == style &&
                    seen.Add(paragraph))
                {
                    result.Add((pageIndex, number, paragraph));
                }
            }

            pageIndex++;
        }

        return result;
    }

    // Word's footnote / endnote separator rule is two inches long, whatever the column (XPS-read on
    // every _probe_fn_* fixture: 72.075 → 216.2pt on a 468pt column); a continuation separator spans
    // the column.
    const float separatorWidthPoints = 144f;

    // The least a split row's fragment takes at the foot of a region: one generous line.
    const float minFragmentHeight = 24f;

    // The rule Word strikes a deleted picture in the line through with: 1.8pt for every size of picture
    // and of run probed (Flow.RevisionRules).
    const float pictureStrike = 1.8f;

    static IEnumerable<PlacedShape> PlaceShape(FloatingShapeElement shape, float x, float y) =>
        shape.Parts().Select(_ => new PlacedShape(x, y, (float) _.WidthPoints, (float) _.HeightPoints, _));

    // One filled with a picture is the picture, and over it the shape's own line, centred on the outline as any
    // shape's is (Word 16, lines of 6 and 12pt round a box, an ellipse and a freeform, 2026-12-24). `played` is
    // the picture where it is a metafile's.
    static IEnumerable<PlacedItem> SharpItems(FloatingShapeElement shape, float x, float y, PlacedImage? played)
    {
        if (shape.ImageData == null)
        {
            return PlaceShape(shape, x, y);
        }

        IEnumerable<PlacedItem> frame = shape.LineColorHex == null ? [] : PlaceShape(shape.Unfilled(), x, y);
        if (played == null &&
            shape is {ImageData: {Length: > 0} picture, ImageContentType: not "image/svg+xml"})
        {
            played = ShapeImage(shape, x, y, picture);
        }

        return played == null ? frame : PlacePicture(played).Concat(frame);
    }

    /// <summary>
    /// What a picture or a shape with soft edges or a blur is painted as without them, which
    /// <see cref="SoftPictures"/> softens.
    /// </summary>
    public static IReadOnlyList<PlacedItem> Sharp(PlacedImage image) =>
        image.Shape is { } shape
            ? [.. SharpItems(shape.Over(image.Width, image.Height), image.X, image.Y, ShapeMetafile(image, shape))]
            : PlacePicture(image with
            {
                Softening = null
            });

    // What a softened shape is filled with, where that is a metafile
    static PlacedImage? ShapeMetafile(PlacedImage image, FloatingShapeElement shape) =>
        image.Metafile == null
            ? null
            : ShapeImage(shape.Over(image.Width, image.Height), image.X, image.Y, null) with
            {
                Metafile = image.Metafile,
                Recolor = image.Recolor
            };

    // A picture-filled shape paints as the picture cut to the shape: the part of it the fill shows
    // (a:srcRect and a:stretch/a:fillRect, folded by the parser) stretched over the box, and the
    // shape's own outline - its contours, or its ellipse - as the clip. brochures/04's brick wall is
    // a triangle cut from a photo that reaches well past the triangle's box; without the two it
    // paints as the whole photo squeezed into the box, over the text beside it. A tiled fill (a:tile)
    // carries its tile for the painter to repeat under that same cut.
    static PlacedImage ShapeImage(FloatingShapeElement shape, float x, float y, byte[]? data) =>
        new(
            x,
            y,
            (float) shape.WidthPoints,
            (float) shape.HeightPoints,
            data,
            shape.RotationDegrees,
            shape.FlipHorizontal,
            shape.FlipVertical,
            ClipToEllipse: shape.Subpaths == null &&
                           shape.Preset == PresetShape.Ellipse,
            ClipSubpaths: shape.Subpaths,
            Crop: shape.ImageCrop,
            Recolor: shape.ImageRecolor,
            Opacity: shape.ImageOpacity,
            Tile: shape.ImageTile)
        {
            ClipLayers = shape.Layers
        };

    // A picture, in the parts its outline cuts it into, and over them the line round it (CutPictureLine). A painter
    // draws the line of one that fills its box, whole, and one with soft edges or a blur keeps its line, which is
    // softened with it (Sharp). A metafile's is what it draws, unless that has to be pixels first
    // (PlacedImage.Metafile).
    static IReadOnlyList<PlacedItem> PlacePicture(PlacedImage picture)
    {
        if (picture.Softening != null ||
            picture is {IsCut: false, Outline: null or {Dashes: null}})
        {
            return Items(picture);
        }

        var parts = Parts(picture with {Outline = null}).SelectMany(Items);
        if (picture.Outline is not { } outline)
        {
            return [.. parts];
        }

        var line = CutPictureLine.Of(
            picture.Width, picture.Height, outline, picture.ClipToEllipse, picture.ClipSubpaths, picture.ClipLayers,
            picture.RotationDegrees, picture.FlipHorizontal, picture.FlipVertical);
        return
        [
            .. parts,
            .. PlaceShape(line, picture.X + (float) line.HorizontalPositionPoints, picture.Y + (float) line.VerticalPositionPoints)
        ];

        static IReadOnlyList<PlacedItem> Items(PlacedImage picture) =>
            picture is {Metafile: not null, Softening: null, Recolor: null, Opacity: >= 1} ? Played(picture) : [picture];
    }

    // The picture once for each path its outline fills, as much lighter or darker as that is, as a shape's fill is:
    // Word 16 fills every one by itself and by the even-odd rule, with the one picture over them all, for a picture cut
    // to an outline and for a shape filled with one alike (24 cases of each, 2026-12-28). PowerPoint 16 and Excel 16
    // do the same with a colour (CustomShapeGeometry).
    static IEnumerable<PlacedImage> Parts(PlacedImage picture)
    {
        if (picture.ClipLayers is not { } layers)
        {
            return [InItsOutline(picture)];
        }

        return layers
            .Where(_ => _.Filled)
            .Select(_ => InItsOutline(picture with
            {
                ClipToEllipse = false,
                ClipSubpaths = _.Subpaths,
                ClipLayers = null,
                Recolor = ImageRecolor.Shaded(picture.Recolor, _.Shade)
            }));
    }

    // The picture in a box that holds all of what it is cut to, where that leaves its own as a callout's tail does: what
    // it shows stays where it was, and it turns about the middle it had.
    static PlacedImage InItsOutline(PlacedImage picture)
    {
        // Less than this is what the chords of a curve, or a rounded number, come to
        const double hair = 0.05;
        if (picture.ClipSubpaths is not { } contours ||
            picture.Width <= 0 ||
            picture.Height <= 0)
        {
            return picture;
        }

        var (left, top, right, bottom) = (0d, 0d, 1d, 1d);
        foreach (var (x, y) in contours.SelectMany(_ => _))
        {
            left = Math.Min(left, x);
            top = Math.Min(top, y);
            right = Math.Max(right, x);
            bottom = Math.Max(bottom, y);
        }

        if (Math.Max(-left, right - 1) * picture.Width < hair &&
            Math.Max(-top, bottom - 1) * picture.Height < hair)
        {
            return picture;
        }

        var (across, down) = (right - left, bottom - top);
        var (width, height) = (picture.Width * across, picture.Height * down);

        // How far the middle of the box goes, turned and mirrored as the picture is
        var middleX = ((left + right) / 2 - 0.5) * picture.Width * (picture.FlipHorizontal ? -1 : 1);
        var middleY = ((top + bottom) / 2 - 0.5) * picture.Height * (picture.FlipVertical ? -1 : 1);
        var (sine, cosine) = Math.SinCos(picture.RotationDegrees * Math.PI / 180);

        // Where the whole picture stands, in shares of its box
        var whole = (picture.Crop ?? ImageCrop.None).Expand(0, 0, 1, 1);
        return picture with
        {
            X = (float) (picture.X + picture.Width / 2 + middleX * cosine - middleY * sine - width / 2),
            Y = (float) (picture.Y + picture.Height / 2 + middleX * sine + middleY * cosine - height / 2),
            Width = (float) width,
            Height = (float) height,
            ClipSubpaths = [.. contours.Select(contour => contour.Select(_ => ((_.X - left) / across, (_.Y - top) / down)).ToList())],
            Crop = new()
            {
                Left = (left - whole.X) / whole.Width,
                Top = (top - whole.Y) / whole.Height,
                Right = (whole.X + whole.Width - right) / whole.Width,
                Bottom = (whole.Y + whole.Height - bottom) / whole.Height
            },
            Tile = picture.Tile is { } tile
                ? tile with
                {
                    Alignment = ImageTileAlignment.TopLeft,
                    OffsetXPoints = tile.Origin(picture.Width, picture.Height).X - left * picture.Width,
                    OffsetYPoints = tile.Origin(picture.Width, picture.Height).Y - top * picture.Height
                }
                : null,
            Metafile = picture.Metafile?.Select(_ => Flow.ShiftItem(_, (float) (-left * picture.Width), (float) (-top * picture.Height))).ToList()
        };
    }

    /// <summary>
    /// A metafile's picture as the shapes and the text it draws (<see cref="PlacedImage.Metafile"/>): cut to its
    /// box where a crop leaves some of it outside, or to its outline; in the line round its box; and mirrored and
    /// turned with that. Word 16 stretches, crops, cuts, mirrors and turns one as it does any other picture, in
    /// the line, floating, in a cell, in a header and in a group (56 pictures of its XPS and PDF, 2026-12-25).
    /// Its recolour and its transparency are left out, for <see cref="SoftPictures"/>.
    /// </summary>
    public static IReadOnlyList<PlacedItem> Played(PlacedImage image)
    {
        IReadOnlyList<PlacedItem> items = [.. (image.Metafile ?? []).Select(_ => Flow.ShiftItem(_, image.X, image.Y))];
        var figures = Figures(image);
        if (figures != null ||
            image.Crop is {IsCropped: true})
        {
            items =
            [
                new PlacedClipGroup(image.X, image.Y, image.Width, image.Height, items)
                {
                    Figures = figures,
                    CutsPicture = true
                }
            ];
        }

        if (image.Outline is { } outline)
        {
            var offset = (float) outline.PathOffset;
            var line = new FloatingShapeElement
            {
                WidthPoints = image.Width + 2 * offset,
                HeightPoints = image.Height + 2 * offset,
                Preset = PresetShape.Rect,
                LineColorHex = outline.ColorHex,
                LineAlpha = outline.Alpha,
                LineWidthPoints = outline.WidthPoints,
                LineJoin = outline.Join,
                LineDashPattern = outline.Dashes,
                RoundCap = outline.RoundCap
            };
            items = [.. items, .. PlaceShape(line, image.X - offset, image.Y - offset)];
        }

        // Mirrored both ways is turned half way round
        var isTurnedOver = image is {FlipHorizontal: true, FlipVertical: true};
        var turn = image.RotationDegrees + (isTurnedOver ? 180 : 0);
        if (turn % 360 == 0 &&
            image.FlipHorizontal == image.FlipVertical)
        {
            return items;
        }

        return
        [
            new PlacedRotatedGroup(image.X, image.Y, image.Width, image.Height, items, turn)
            {
                FlipHorizontal = image.FlipHorizontal && !isTurnedOver,
                FlipVertical = image.FlipVertical && !isTurnedOver
            }
        ];
    }

    // The outline a picture is cut to as the figures of a clip, in points from its corner; null for one that is not.
    static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Figures(PlacedImage image)
    {
        // Within a tenth of a point of an ellipse 1000pt across
        const int corners = 160;
        var outline = image.ClipToEllipse
            ? [Enumerable.Range(0, corners).Select(_ => (0.5 + Math.Cos(_ * Math.Tau / corners) / 2, 0.5 + Math.Sin(_ * Math.Tau / corners) / 2)).ToList()]
            : image.ClipSubpaths;
        if (outline == null)
        {
            return null;
        }

        // A clip's figures cover what they wind round, and a picture's cut what they cover an odd number of times
        return EvenOddOutline.Of([.. outline.Where(_ => _.Count > 2).Select(figure => figure.Select(point => (point.X * image.Width, point.Y * image.Height)).ToList())]);
    }

    // What a footnote area stacks, top down: the separator (its paragraph's mark line carrying the 2in
    // rule) or the continuation separator (the full-width rule), a note's text line, or a note's table.
    // Heights stack from the area's top; the area's bottom is the page's content bottom.
    enum NoteRowKind
    {
        Separator,
        ContinuationSeparator,
        Line,
        Table
    }

    // Before and After: the paragraph's spacing kept above its first line and under its last (SpaceAbove),
    // part of the row since Word never parts the two from their line where a note runs over a page.
    // Word-probed 2026-12-24 (notes of one-line paragraphs, spaced 3 to 24pt before, after or both, run
    // over two to four pages): a page's last paragraph fits only with its space after, which stays on the
    // page under it, and the next page opens with the excess of its first one's space before over that —
    // 13pt for 13 before and none after, 11 for 19 and 8, none for 8 and 19.
    sealed record NoteRow(NoteRowKind Kind, float ContentHeight, ParagraphElement? Paragraph = null, LaidOutLine Line = default, int LineIndex = 0, TableElement? Table = null)
    {
        public float Before { get; init; }

        public float After { get; init; }

        public float Height => Before + ContentHeight + After;
    }

    // One column's footnote area on the in-progress page.
    sealed class NoteArea
    {
        public List<NoteRow> Rows { get; } = [];

        public float Height { get; set; }
    }

    // One document's flow state. A fresh instance per Layout call keeps the cursor, the in-progress page
    // and the emitted pages together without leaking between runs (the Fragmenter itself is reusable).
    sealed class Flow(
        CanonicalParagraphMeasurer measurer,
        CompatibilitySettings compatibility,
        PageSettings page,
        HeaderFooterContent? header,
        HeaderFooterContent? footer,
        HeaderFooterContent? firstPageHeader,
        HeaderFooterContent? firstPageFooter,
        HeaderFooterContent? evenPageHeader,
        HeaderFooterContent? evenPageFooter,
        DocumentNotes? notes)
    {
        // The current section's geometry. Mutable: a section break with new section settings switches these
        // to the new page size, margins and column layout (ApplyGeometry). The initial values are the
        // document's first section, from the constructor's page.
        PageSettings current = page;

        // Set in Run from the first page's reserved top, which cannot be a field initializer: HeaderReservedTop
        // measures the header band, so it reads the caches this class owns.
        float contentTop;

        // The bottom the flow breaks against. Equal to pageContentBottom — the bottom margin — until a
        // footnote area opens on the current column, when it rises by the area's height
        // (RefreshContentBottom): Word's body stops where the notes begin (_probe_fn_d, 40 of 44 lines).
        float contentBottom = (float) (page.HeightPoints - page.MarginBottom - page.FillAllowancePoints);
        float pageContentBottom = (float) (page.HeightPoints - page.MarginBottom - page.FillAllowancePoints);
        float contentHeight;
        float fullContentLeft = (float) page.MarginLeft;
        float fullContentWidth = (float) (page.WidthPoints - page.MarginLeft - page.MarginRight);
        int columnCount = Math.Max(1, page.ColumnCount);
        float columnWidth = (float) page.ColumnWidth;
        float columnSpacing = (float) page.ColumnSpacing;
        readonly List<LaidOutPage> pages = [];

        // Told the count of finished pages each time one is kept (Fragmenter.Layout's onPage).
        public Action<int>? OnPage { get; init; }

        // The last page the caller reads (Fragmenter.Layout's lastPage): once it is finished, the
        // elements after are not placed.
        public int? LastPage { get; init; }

        // Handed each page as soon as nothing can change it any more (Fragmenter.Pages): at the end of
        // each element and of each table row, every page finished by then, which the flow then lets go
        // of. Its page fields read the page total and the section's pages from Numbering, and without
        // it they are read without them, as the caller then sets this only for a document where nothing
        // reads them (Fragmenter.PagesStream). The pages unfinished when the flow ends come in its
        // document, as they all do without it.
        public Action<LaidOutPage>? OnPageReady { get; init; }

        // Past this many finished pages, a flow that hands none on (OnPageReady) lets each go as it
        // finishes it, as one that hands them on does, to count the pages rather than keep them
        // (Fragmenter.CountedPages): its document then holds only the pages unfinished at its end.
        // Null keeps every page.
        public int? CountPast { get; init; }

        // What each page's fields read, where an earlier flow of the same document counted its pages
        // (Fragmenter.CountedPages): the pages this one hands on read the page total and their
        // sections' pages from it.
        public PageNumbering[]? Numbering { get; init; }

        // How many pages have been let go (OnPageReady, CountPast), and the number the next counts on
        // from (PageNumbers).
        int released;
        int releasedNumber;

        public int Released => released;

        // The pages finished so far.
        public int PageCount => bodies.Count;

        List<PlacedItem> items = [];

        // A finished page, kept until the flow ends so the bands can resolve NUMPAGES. Started is the
        // section the page started in (pageStarted): the page is that section's, its size, header,
        // footer, page border and numbering. Settings is the section it ended in, whose number format and
        // chapter a page field in its body reads, and Regions where a continuous break switched its
        // columns (pageRegions). SectionFirst marks the first page of a section (it takes the w:titlePg
        // variant and a w:pgNumType restart); Filler marks a parity blank Word inserts bare — no header,
        // no footer, not counted in its section's pages (_probe_sect_b's page 4). RestartAfter is the
        // restart of a continuous section that began on the page (pageRestartAfter), which numbers the
        // page after.
        readonly record struct PageBody(
            IReadOnlyList<PlacedItem> Items,
            PageSettings Settings,
            PageSettings Started,
            IReadOnlyList<ColumnRegion> Regions,
            bool SectionFirst,
            bool Filler,
            int? RestartAfter);

        readonly List<PageBody> bodies = [];

        // True while the in-progress page is the first of its section; the filler flag is raised only
        // for the parity blanks ApplySectionBreak emits.
        bool pageStartsSection = true;
        bool currentPageFiller;

        // The settings of the section the in-progress page started in, taken as the page opens. A page a
        // continuous break falls on is the section's in force at its START: it shows that section's
        // header and footer, its w:titlePg, its page-number restart and its page border, and the next
        // section's from the page after (_probe_contband; _probe_contcols and _probe_contrestart,
        // 2026-12-09, with the break into three columns). `current` will not do: a continuous break that
        // changes the column count adopts its section's settings at once (ApplySectionBreak). A patents
        // journal converted from PDF lost its 5274 restart that way, its pages numbered physically.
        PageSettings pageStarted = page;

        // The column layouts continuous breaks switched the in-progress page to, each from the y its
        // columns begin at: what places a paragraph's edit box in the columns it was set in
        // (LaidOutPage.ColumnsAt), now that the page reports the section it started in.
        List<ColumnRegion> pageRegions = [];

        // The w:pgNumType/@w:start of the last continuous section that began on the in-progress page. It
        // does not renumber that page, which reads its starting section's number, body fields included;
        // the page after counts on from it (_probe_contrestart: a continuous section begun on page 1 at
        // start=20 leaves page 1 reading 1, and page 2 reads 21).
        int? pageRestartAfter;

        // The band set for a section that carries none (an HTML document, hand-built settings): the
        // document-level parts this flow was given, which for a parsed DOCX are section 1's.
        readonly SectionBands defaultBands = new()
        {
            Header = header,
            Footer = footer,
            FirstPageHeader = firstPageHeader,
            FirstPageFooter = firstPageFooter,
            EvenPageHeader = evenPageHeader,
            EvenPageFooter = evenPageFooter,
            EvenAndOddHeaders = evenPageHeader != null || evenPageFooter != null
        };

        SectionBands Bands(PageSettings settings) => settings.Bands ?? defaultBands;

        // Body floating shapes/images, each tagged with the page it was anchored on and whether it paints
        // behind the text; assembled into their page's items once the flow ends. Order is the float's place
        // in the document's own sequence of floats, which is the order a page paints them in: the
        // parser has already put each run of floats in z-order, and a page-anchored float that waits
        // in pendingFloats for its page must not fall behind a paragraph-anchored one declared after
        // it for the waiting (page_vertical_alignment's two overlapping squares swapped over).
        readonly List<(int Page, PlacedItem Item, bool Behind, int Order)> bodyFloats = [];

        int floatOrder;

        // Where in bodyFloats the floats emitted since the last non-float element begin.
        int floatRunStart;

        // Absolutely-positioned body floats (page/margin anchor) awaiting page resolution: their element is
        // reached before the content they belong to has flowed, so the page is only known once the next
        // visible line or row commits (a page-2 background is declared before page-1 finishes). Resolved into
        // bodyFloats there; a flow-anchored float never lands here — its page is the emit-time cursor page.
        readonly List<(PlacedItem Item, bool Behind, int Order)> pendingFloats = [];

        // Boxes a wrapping float (wp:wrapSquare / wrapTight / wrapThrough / wrapTopAndBottom) carves out of
        // the text measure, in absolute page points. Page-scoped: cleared when a page starts, since a float
        // never carries its exclusion across a break. A wrapNone or behind-text float registers nothing —
        // overlap is its design.
        readonly WrapObstacles obstacles = new();

        // A drop cap's paragraph, held back until the paragraph it drops into is placed (HoldsDropCap):
        // it is drawn beside that paragraph's first lines rather than above them.
        ParagraphElement? pendingDropCap;
        int currentColumn;

        float y;

        // Y where the current page's columns begin. Normally the content top, but a continuous section break
        // that switches column count starts the new columns at the break point (below a full-width masthead),
        // so each column on that page tops out there rather than at the page top. Reset to the content top on
        // every new page. Set in Run alongside contentTop.
        float columnTop;

        // Top of the current *region* — a fresh column or a fresh page. Space-before is dropped here and a
        // line/row is never pushed off it (nothing better to do), the same rule at a column or page top.
        bool atRegionTop = true;

        float lastAfter;

        // Style and contextual-spacing flag of the previous flow paragraph, for w:contextualSpacing: a
        // contextual paragraph drops its own space-before against a same-style paragraph before it and
        // its own space-after against one after it (ParagraphGap) — Word's tight address blocks and list
        // runs. A table breaks the run and clears lastIsParagraph, so nothing after it shares a style
        // with what came before.
        bool lastContextual;
        string? lastStyleId;

        bool lastIsParagraph;

        // Whether the flow element just placed keeps with the one being placed (w:keepNext — see
        // KeepsWithNext). Keep never breaks across that boundary, so it is no place to push the element to
        // the next region: once a chain has had its one chance to move — at its first element — its
        // later elements may split inside themselves but not move whole away from the element before.
        bool keptBefore;

        bool currentPageExplicit;

        // True while the current page was started by a non-continuous section break — Word KEEPS a
        // paragraph's spacing-before at the top of such a page (a new page setup), unlike a page
        // reached by automatic overflow (business-plans/08's page 2 ran 22pt high without this).
        bool currentPageSectionStart;

        // The trailing after-spacing of the page that just finished. Word's flow adds a paragraph's
        // after when it completes and the NEXT paragraph adds only the excess of its before — and that
        // carry survives a section-break page boundary: business-plans/08's page-2 Heading1
        // (before=30pt) sits 22pt below the margin because the previous page's 8pt after already
        // "spent" part of it. Captured in FinishPage before lastAfter resets.
        float pageCarriedAfter;

        // The w:vAlign of the section flowing now. Tracked apart from `current` because a same-column
        // continuous break adopts no geometry, yet its section's alignment governs the pages it fills.
        PageVerticalAlignment verticalAlignment = page.VerticalAlignment;

        // True once a continuous break has landed on the in-progress page after content: Word top-aligns
        // a page that carries two sections, whichever of them asked for alignment (_probe_valign J/K).
        bool pageMixesSections;

        // True while a paragraph is part-placed, so a page it overflows closes without the paragraph's
        // space-after (lastAfter is still the previous paragraph's then).
        bool paragraphOpen;

        // A continuous break's section settings, adopted in full when the page it landed on ends — until
        // then that page keeps the margins it started with (see ApplySectionBreak).
        PageSettings? pendingSettings;

        // Lines counted so far for w:lnNumType numbering — body flow lines of non-suppressed
        // paragraphs. Reset per page (restart="newPage") in FinishPage and per section
        // (restart="newSection") in ApplySectionBreak; "continuous" never resets.
        int lineNumberCount;

        // The open w:pBdr border run: consecutive paragraphs whose borders, border spaces and indents all
        // match get ONE box around the lot, not one box each (see ParagraphProperties.SharesBorderGroupWith).
        // Held open across paragraphs because the box's bottom is not known until the run ends — the run is
        // emitted by FlushBorderRun. Null when no bordered run is open.
        //
        // Top/Bottom are the first member's first line top and the last member's last line bottom, so every
        // gap BETWEEN members — including their spacing-after — falls inside the box, which is what Word
        // draws (probe group E: two paragraphs 12pt apart share one box spanning the gap).
        ParagraphProperties? borderRunProperties;
        float borderRunTop;

        float borderRunBottom;

        // The run's content width, taken from its first member. Members share indents by construction, so
        // this only differs if a wrapping float narrows a later member's measure — rare enough that Word's
        // behaviour there is unprobed, and the first member's measure is the honest default.
        float borderRunWidth;

        // Y of each internal member boundary that a visible w:between edge rules.
        readonly List<float> borderRunBetweens = [];

        // Where in `items` the run's first member began, so a shaded box's fill can be INSERTED
        // there — behind the member lines already placed — rather than appended over them.
        int borderRunItemsIndex;

        // Left edge of the current column, in points from the page's left.
        float ColumnLeft => ColumnLeftAt(currentColumn);

        // Left edge of a column of the current section. A column recorded under a section with more
        // columns stands in the last one.
        float ColumnLeftAt(int column) => fullContentLeft + Math.Min(column, columnCount - 1) * (columnWidth + columnSpacing);

        // Top of a fresh *page* — the first column's region top. Page-level breaks skip when already here.
        bool AtPageTop => atRegionTop &&
                          currentColumn == 0;

        // Adopts a new section's page geometry — page size, margins and column layout — recomputing the
        // derived content box and column metrics so subsequent flow uses the new section's dimensions.
        void ApplyGeometry(PageSettings settings)
        {
            current = settings;
            contentTop = HeaderReservedTop(settings, Bands(settings).Header);
            pageContentBottom = FooterReservedBottom(settings, Bands(settings).Footer);
            contentHeight = pageContentBottom - contentTop;
            fullContentLeft = (float) settings.MarginLeft;
            fullContentWidth = (float) (settings.WidthPoints - settings.MarginLeft - settings.MarginRight);
            columnCount = Math.Max(1, settings.ColumnCount);
            columnWidth = (float) settings.ColumnWidth;
            columnSpacing = (float) settings.ColumnSpacing;
            if (noteAreas.Length < columnCount)
            {
                Array.Resize(ref noteAreas, columnCount);
            }

            RefreshContentBottom();
        }

        // Footnote areas of the in-progress page, one per column — Word stacks a column's notes under
        // that column. Null until a column's first note; emitted into the page by EmitNoteAreas.
        NoteArea?[] noteAreas = new NoteArea?[Math.Max(1, page.ColumnCount)];

        // Note rows that missed their page and continue on the next, under the continuation separator.
        readonly List<NoteRow> pendingNoteRows = [];

        // Footnotes already given their area (a repeat citation places nothing more), and the endnotes
        // cited so far in citation order — flowed after the body by PlaceEndnotes.
        readonly HashSet<string> placedFootnotes = [];
        readonly List<string> citedEndnotes = [];

        // A note's rows, built once per column width.
        readonly Dictionary<(string Id, float Width), IReadOnlyList<NoteRow>> noteRowsCache = [];

        float NoteAreaHeight(int column)
        {
            if (column < noteAreas.Length &&
                noteAreas[column] is { } area)
            {
                return area.Height;
            }

            return 0;
        }

        void RefreshContentBottom() => contentBottom = pageContentBottom - NoteAreaHeight(currentColumn);

        // Where each column's body ended on the in-progress page, for footnotes set beneath the text.
        float[] columnBottoms = new float[Math.Max(1, page.ColumnCount)];

        void RecordColumnBottom()
        {
            if (columnBottoms.Length < columnCount)
            {
                Array.Resize(ref columnBottoms, columnCount);
            }

            if (currentColumn < columnBottoms.Length)
            {
                columnBottoms[currentColumn] = y;
            }
        }

        // The rows a footnote's body stacks into: each paragraph's lines wrapped to the column, with its
        // spacing (the last note's after-spacing counts too — document_capture/01's note ends 8pt above the
        // margin).
        IReadOnlyList<NoteRow> NoteRows(string id)
        {
            if (noteRowsCache.TryGetValue((id, columnWidth), out var cached))
            {
                return cached;
            }

            var rows = new List<NoteRow>();
            if (notes != null &&
                notes.Footnotes.TryGetValue(id, out var elements))
            {
                foreach (var element in elements)
                {
                    // A table in a note stands in the area whole, as one row.
                    if (element is TableElement table)
                    {
                        if (NestedTableHeight(table, columnWidth) is var tableHeight and > 0)
                        {
                            AppendNoteRows(rows, [new(NoteRowKind.Table, tableHeight, Table: table)]);
                        }

                        continue;
                    }

                    if (element is not ParagraphElement paragraph)
                    {
                        continue;
                    }

                    var properties = paragraph.Properties;
                    var lines = measurer.LayoutLineContents(paragraph, columnWidth);
                    AppendNoteRows(
                        rows,
                        [
                            .. lines.Select((line, lineIndex) => new NoteRow(NoteRowKind.Line, line.Height, paragraph, line, lineIndex)
                            {
                                Before = lineIndex == 0 ? (float) properties.SpacingBeforePoints : 0,
                                After = lineIndex == lines.Count - 1 ? (float) properties.SpacingAfterPoints : 0
                            })
                        ]);
                }
            }

            noteRowsCache[(id, columnWidth)] = rows;
            return rows;
        }

        // Stacks rows under others, the paragraphs either side of the join sharing their spacing as two of
        // the body do (ParagraphGap), whether they are of one note or of two. Word-probed 2026-12-24 (three
        // paragraphs of a note, then a note each: 10pt after then 30 before leaves 30, 20 then 5 leaves 20,
        // two contextual of one style nothing; before and after a table in a note both count whole). A
        // separator shares nothing: its space after and the first note's before add up (20 and 30 leave 50).
        static void AppendNoteRows(List<NoteRow> rows, IReadOnlyList<NoteRow> added)
        {
            if (added.Count == 0)
            {
                return;
            }

            var join = rows.Count;
            rows.AddRange(added);
            if (join == 0 ||
                rows[join - 1].Kind is NoteRowKind.Separator or NoteRowKind.ContinuationSeparator)
            {
                return;
            }

            var above = rows[join - 1];
            var below = rows[join];
            var space = above.Paragraph is { } paragraph ? SpaceAbove.Paragraph(paragraph.Properties) : default;
            if (below.Table is { } table)
            {
                rows[join - 1] = above with {After = space.BeforeTable(table)};
                return;
            }

            var (after, before) = space.Between(below.Paragraph!.Properties);
            rows[join - 1] = above with {After = after};
            rows[join] = below with {Before = before};
        }

        // A separator's row: its paragraph's mark line — the paragraph STYLE's line, since Word ignores
        // any run formatting on the entry (DocumentParser.ParseSeparatorParagraph) — plus the
        // paragraph's own spacing. The rule itself is drawn when the area is emitted.
        //
        // The continuation is set as the SEPARATOR's paragraph is, whatever its own says. Word-probed
        // 2026-12-24 (a note run over a page, both separators with 0, 20 or 45pt before or after): the second
        // page's rule and body followed the first separator's spacing in all sixteen pairs.
        NoteRow SeparatorRow(bool continuation)
        {
            var paragraph = notes!.FootnoteSeparator;
            var lines = measurer.LayoutLineContents(paragraph, columnWidth);
            var line = lines.Count > 0 ? lines[0] : default;
            return new(continuation ? NoteRowKind.ContinuationSeparator : NoteRowKind.Separator, line.Height, paragraph, line)
            {
                Before = (float) paragraph.Properties.SpacingBeforePoints,
                After = (float) paragraph.Properties.SpacingAfterPoints
            };
        }

        // New notes' rows under the row their area ends with, or under the separator that opens the area
        // when `above` is null. The first is that row or separator as the notes leave it: the last note's
        // space after is shared with theirs (AppendNoteRows).
        List<NoteRow> NewNoteRows(List<string> ids, NoteRow? above)
        {
            List<NoteRow> rows = [above ?? SeparatorRow(continuation: false)];
            foreach (var id in ids)
            {
                AppendNoteRows(rows, NoteRows(id));
            }

            return rows;
        }

        // The row the current column's area ends with, null while it holds none.
        NoteRow? LastNoteRow() =>
            currentColumn < noteAreas.Length &&
            noteAreas[currentColumn] is {Rows: [.., var last]}
                ? last
                : null;

        // The footnotes a line cites that have no area yet, in citation order; null when none. Nothing
        // is placed while earlier notes are still spilling to the next page — a later note queues
        // behind them (CommitLineNotes) rather than jumping ahead.
        List<string>? NewFootnotes(LaidOutLine line)
        {
            if (notes == null || pendingNoteRows.Count > 0 || line.FootnoteReferenceIds is not {Count: > 0} ids)
            {
                return null;
            }

            List<string>? result = null;
            foreach (var id in ids)
            {
                if (!placedFootnotes.Contains(id) &&
                    notes.Footnotes.ContainsKey(id) &&
                    (result == null || !result.Contains(id)))
                {
                    (result ??= []).Add(id);
                }
            }

            return result;
        }

        // The least a citing line's new notes need under it: the separator when the column's area is
        // still empty, then everything up to and including the first note line — Word keeps a
        // reference and its note's first line together (_probe_fn_e: line 42 stays on page 1 with the
        // separator and one line of its six-paragraph note, the other five continue on page 2).
        // A note paragraph under widow control keeps two of its lines together there too, so the citing
        // line needs its second line as well, when it has one (_probe_fn_widow50: room under the reference
        // for one line of a six-line note paragraph, and Word carries the citing line to the next page).
        // A one-line paragraph needs its space after as well: 50pt after moved the citing line to the next
        // page 50pt sooner, as 50pt before did (probed 2026-12-24, the line lowered 6pt at a time).
        float NoteMinimum(List<string> ids, NoteRow? above)
        {
            var rows = NewNoteRows(ids, above);
            var total = rows[0].Height - (above?.Height ?? 0);
            for (var index = 1; index < rows.Count; index++)
            {
                var row = rows[index];
                total += row.Height;
                if (row.Kind is NoteRowKind.Table)
                {
                    break;
                }

                if (row.Kind is NoteRowKind.Line)
                {
                    if (row.Paragraph!.Properties.WidowControl &&
                        index + 1 < rows.Count &&
                        rows[index + 1] is {Kind: NoteRowKind.Line} second &&
                        ReferenceEquals(second.Paragraph, row.Paragraph))
                    {
                        total += second.Height;
                    }

                    break;
                }
            }

            return total;
        }

        // Everything the line's new notes would take, were the page to hold it all, `above` becoming the
        // row they end with.
        float NoteTotal(List<string> ids, ref NoteRow? above)
        {
            var rows = NewNoteRows(ids, above);
            var total = rows[0].Height - (above?.Height ?? 0);
            for (var index = 1; index < rows.Count; index++)
            {
                total += rows[index].Height;
            }

            above = rows[^1];
            return total;
        }

        // Opens the current column's area for a body item's new footnotes, at the item's bottom: as many
        // rows as fit down to the page's content bottom, always through the first note line, the rest
        // carried to the next page under the continuation separator. Word splits a note at a line
        // boundary and lets the note displace the body that follows its reference (_probe_fn_f: a
        // 70-paragraph note cited on line 3 fills page 1 from line 3 down, lines 4-10 open page 2 and
        // the note's remainder sits at that page's bottom). Nothing of the body follows on a page its note
        // runs on from, though the row carried over was taller than a line of it: with 40pt before each
        // paragraph of a note, the 40pt left under the reference stayed empty (probed 2026-12-24).
        void CommitFootnotes(List<string> ids, float bodyBottom, float spaceAfter = 0)
        {
            var area = noteAreas[currentColumn] ??= new();
            var above = LastNoteRow();
            var rows = NewNoteRows(ids, above);
            if (above != null)
            {
                area.Rows[^1] = rows[0];
                area.Height += rows[0].Height - above.Height;
                rows.RemoveAt(0);
            }

            foreach (var id in ids)
            {
                placedFootnotes.Add(id);
            }

            AcceptNoteRows(area, rows, pageContentBottom - bodyBottom - spaceAfter - area.Height);
            RefreshContentBottom();
            if (pendingNoteRows.Count > 0)
            {
                contentBottom = Math.Min(contentBottom, bodyBottom);
            }
        }

        // Takes rows into an area while they fit the room given, never stopping before the first text
        // line (the reference is already on this page, so its note's first line must be too); the
        // remainder queues for the next page.
        void AcceptNoteRows(NoteArea area, List<NoteRow> rows, float available)
        {
            var placedLine = false;
            var used = 0f;
            var accepted = 0;
            foreach (var row in rows)
            {
                if (placedLine &&
                    used + row.Height > available + 0.01f)
                {
                    break;
                }

                used += row.Height;
                accepted++;
                placedLine |= row.Kind is NoteRowKind.Line or NoteRowKind.Table;
            }

            accepted = WidowOrphanSplit(rows, accepted);
            used = 0;
            for (var index = 0; index < accepted; index++)
            {
                used += rows[index].Height;
            }

            area.Rows.AddRange(rows.Take(accepted));
            area.Height += used;
            pendingNoteRows.AddRange(rows.Skip(accepted));
        }

        // Where a note split inside a paragraph under widow control has to fall instead: never one line
        // alone overleaf (a line more is carried), never one line alone above the split (the paragraph
        // goes whole, unless it holds the first line the reference needs). Word-probed on a six-line
        // note paragraph of 20pt lines cited lower down a page each time (_probe_fn_widow44-50): 4 and 2
        // where five fit, then 4/2, 3/3, 2/4, 2/4, and at one line of room the citing line moves.
        static int WidowOrphanSplit(List<NoteRow> rows, int accepted)
        {
            if (accepted <= 0 ||
                accepted >= rows.Count ||
                rows[accepted - 1] is not {Kind: NoteRowKind.Line, Paragraph: { } paragraph} ||
                rows[accepted] is not {Kind: NoteRowKind.Line} next ||
                !ReferenceEquals(next.Paragraph, paragraph) ||
                !paragraph.Properties.WidowControl)
            {
                return accepted;
            }

            int LinesBefore(int split)
            {
                var count = 0;
                for (var index = split - 1; index >= 0 && rows[index].Kind == NoteRowKind.Line && ReferenceEquals(rows[index].Paragraph, paragraph); index--)
                {
                    count++;
                }

                return count;
            }

            var after = 0;
            for (var index = accepted; index < rows.Count && rows[index].Kind == NoteRowKind.Line && ReferenceEquals(rows[index].Paragraph, paragraph); index++)
            {
                after++;
            }

            if (after == 1 &&
                LinesBefore(accepted) > 1)
            {
                accepted--;
            }

            var before = LinesBefore(accepted);
            if (before == 1)
            {
                // The paragraph goes whole when a line of an earlier note or paragraph stays behind;
                // otherwise this is the reference's own first line, which has to stay
                var start = accepted - 1;
                if (rows.Take(start).Any(_ => _.Kind is NoteRowKind.Line or NoteRowKind.Table))
                {
                    accepted = start;
                }
            }

            return accepted;
        }

        // A placed line's notes: its footnotes open the column's area (or queue behind notes already
        // spilling), its endnotes join the document-end list. spaceAfter is what a paragraph's last line
        // keeps clear under it (PlaceParagraph).
        void CommitLineNotes(LaidOutLine line, float bodyBottom, float spaceAfter)
        {
            if (line.EndnoteReferenceIds is {Count: > 0} endnoteIds)
            {
                CiteEndnotes(endnoteIds);
            }

            if (line.FootnoteReferenceIds is not {Count: > 0} || notes == null)
            {
                return;
            }

            if (pendingNoteRows.Count > 0)
            {
                foreach (var id in line.FootnoteReferenceIds)
                {
                    if (placedFootnotes.Add(id) &&
                        notes.Footnotes.ContainsKey(id))
                    {
                        AppendNoteRows(pendingNoteRows, NoteRows(id));
                    }
                }

                return;
            }

            if (NewFootnotes(line) is { } ids)
            {
                CommitFootnotes(ids, bodyBottom, spaceAfter);
            }
        }

        void CiteEndnotes(IReadOnlyList<string> ids)
        {
            foreach (var id in ids)
            {
                if (!citedEndnotes.Contains(id))
                {
                    citedEndnotes.Add(id);
                }
            }
        }

        // A placed table row's notes, from the paragraphs in its cells: the row is already down, so its
        // footnotes open the area under it in document order (_probe_fn_k: two cell references and one
        // after the table stack 1, 2, 3 at the page bottom).
        void CommitRowNotes(TableRow row, float rowBottom) =>
            CommitNotes(row.Cells.SelectMany(_ => _.Content), rowBottom);

        // The notes cited in content that is not placed line by line, at `bottom` of what holds it.
        void CommitNotes(IEnumerable<DocumentElement> content, float bottom)
        {
            if (notes == null)
            {
                return;
            }

            List<string> footnoteIds = [];
            List<string> endnoteIds = [];
            CollectNoteReferences(content, footnoteIds, endnoteIds);
            CiteEndnotes(endnoteIds);
            if (footnoteIds.Count == 0)
            {
                return;
            }

            if (pendingNoteRows.Count > 0)
            {
                foreach (var id in footnoteIds)
                {
                    if (placedFootnotes.Add(id) &&
                        notes.Footnotes.ContainsKey(id))
                    {
                        AppendNoteRows(pendingNoteRows, NoteRows(id));
                    }
                }

                return;
            }

            var fresh = footnoteIds.Where(_ => !placedFootnotes.Contains(_) &&
                                               notes.Footnotes.ContainsKey(_)).Distinct().ToList();
            if (fresh.Count > 0)
            {
                CommitFootnotes(fresh, bottom);
            }
        }

        static void CollectNoteReferences(IEnumerable<DocumentElement> elements, List<string> footnoteIds, List<string> endnoteIds)
        {
            foreach (var element in elements)
            {
                switch (element)
                {
                    case ParagraphElement paragraph:
                        CollectNoteReferences(paragraph, footnoteIds, endnoteIds);
                        break;
                    case ContentControlElement {CellParagraph: { } controlParagraph}:
                        CollectNoteReferences(controlParagraph, footnoteIds, endnoteIds);
                        break;
                    case TableElement nested:
                        foreach (var row in nested.Rows)
                        {
                            foreach (var cell in row.Cells)
                            {
                                CollectNoteReferences(cell.Content, footnoteIds, endnoteIds);
                            }
                        }

                        break;
                }
            }
        }

        static void CollectNoteReferences(ParagraphElement paragraph, List<string> footnoteIds, List<string> endnoteIds)
        {
            foreach (var run in paragraph.Runs)
            {
                if (run.FootnoteReferenceId is { } footnoteId)
                {
                    footnoteIds.Add(footnoteId);
                }

                if (run.EndnoteReferenceId is { } endnoteId)
                {
                    endnoteIds.Add(endnoteId);
                }
            }
        }

        // A page opens with the rows carried from the previous page, under the continuation separator,
        // taking as much of the page as they need; the body flows above them (_probe_fn_f page 2: seven
        // body lines at the top, the note's last thirty at the bottom under a full-width rule). While there
        // is still more to carry the page is the note's alone, and the body goes on at the next: a citing
        // paragraph's neighbour came on page 5 after a note that ended there, pages 2 to 4 holding nothing
        // else (probed 2026-12-24, with 40pt to spare on each).
        void PullPendingNotes()
        {
            if (pendingNoteRows.Count == 0)
            {
                return;
            }

            var area = noteAreas[0] ??= new();
            List<NoteRow> rows = [SeparatorRow(continuation: true), .. pendingNoteRows];
            pendingNoteRows.Clear();
            AcceptNoteRows(area, rows, pageContentBottom - contentTop);
            RefreshContentBottom();
            if (pendingNoteRows.Count > 0)
            {
                var carriedAfter = pageCarriedAfter;
                AdvanceColumnOrPage();
                pageCarriedAfter = carriedAfter;
            }
        }

        // Lays each column's footnote area out upward from the page's content bottom, the rows stacking
        // from (bottom − height). A separator's rule is the mark font's strikethrough stroke on the mark
        // line's baseline (CanonicalParagraphMeasurer.StrikeoutBand), two inches long — the column width
        // for a continuation.
        void EmitNoteAreas()
        {
            RecordColumnBottom();
            for (var column = 0; column < noteAreas.Length; column++)
            {
                if (noteAreas[column] is not {Rows.Count: > 0} area)
                {
                    continue;
                }

                var left = fullContentLeft + column * (columnWidth + columnSpacing);
                // Under w:pos="beneathText" the area opens at the body's bottom, the separator's line
                // straight under the last line's box (_probe_fn_beneathsect / _probe_fn_beneathbig, 12pt
                // and 48pt Aptos on 278/240 lines: the first note baseline 31.56 and 48.60pt under the
                // last body baseline, the line's descent and the leading its auto multiple hangs under
                // it, then a single 12pt separator line, to 0.11pt).
                var top = current.FootnotesBeneathText &&
                          column < columnBottoms.Length &&
                          columnBottoms[column] is > 0 and var bodyBottom
                    ? Math.Min(bodyBottom, pageContentBottom - area.Height)
                    : pageContentBottom - area.Height;
                foreach (var row in area.Rows)
                {
                    switch (row.Kind)
                    {
                        case NoteRowKind.Separator:
                        case NoteRowKind.ContinuationSeparator:
                            var width = row.Kind == NoteRowKind.Separator ? Math.Min(separatorWidthPoints, columnWidth) : columnWidth;
                            items.Add(SeparatorRule(row.Paragraph!, row.Line, left, top + row.Before, width));
                            break;
                        case NoteRowKind.Line:
                            items.Add(NoteLine(row, left, top + row.Before));
                            break;
                        case NoteRowKind.Table:
                            items.AddRange(LayoutNestedTable(row.Table!, left, top, columnWidth).Items);
                            break;
                    }

                    top += row.Height;
                }
            }
        }

        // The separator rule for a mark line whose top sits at lineTop: the font's strikethrough
        // stroke, drawn as a filled band (Word's XPS draws it as a filled rectangle too).
        PlacedShading SeparatorRule(ParagraphElement paragraph, LaidOutLine line, float left, float lineTop, float width)
        {
            var (above, thickness) = measurer.StrikeoutBand(CanonicalParagraphMeasurer.MarkFont(paragraph));
            return new(left, lineTop + line.Ascent - above, width, thickness, "000000");
        }

        // A note line placed in its area, indented and aligned as LayoutBand places a band line.
        PlacedLine NoteLine(NoteRow row, float left, float top)
        {
            var paragraph = row.Paragraph!;
            var properties = paragraph.Properties;
            var availableWidth = columnWidth - (float) properties.LeftIndentPoints - (float) properties.RightIndentPoints;
            var indentLeft = left + (float) properties.LeftIndentPoints;
            var firstLineShift = FirstLineIndentOffset(properties, row.LineIndex);
            var (lineLeft, textStart) = LineStart(properties, properties.Alignment, indentLeft, firstLineShift, availableWidth - firstLineShift, row.Line.Width);
            var baseline = top + row.Line.Ascent;
            return new(lineLeft, top, row.Line.Width, row.Line.Height, baseline, paragraph, row.LineIndex, LineRuns(paragraph, row.Line, row.LineIndex, lineLeft, textStart), MapImages(paragraph, row.Line, lineLeft, baseline));
        }

        // The endnotes cited anywhere in the body flow after it under their separator, as ordinary
        // paragraphs: Word ends the document with them rather than pinning them (document_capture/01,
        // _probe_fn_a). The separator keeps the first note line with it — when the two miss the space
        // left, the block starts the next page (_probe_fn_h: 43 body lines, then the block on page 2 at
        // the margin top).
        void PlaceEndnotes()
        {
            if (notes == null || citedEndnotes.Count == 0)
            {
                return;
            }

            FlushBorderRun();
            var separator = notes.EndnoteSeparator;
            var separatorLines = measurer.LayoutLineContents(separator, columnWidth);
            var separatorLine = separatorLines.Count > 0 ? separatorLines[0] : default;
            // Word ignores the separator paragraph's space before here, and adds its space after to the first
            // note's space before rather than keeping the larger. Word-probed 2026-12-24: 20pt before left the
            // rule where none did, and 20 after with 30 before, or 30 with 20, stood the note 50pt lower.
            var separatorAfter = (float) separator.Properties.SpacingAfterPoints;
            // Strict against the bottom, not HasSpaceFor's 2% slack: _probe_fn_h's 43 lines leave 18pt,
            // the block needs 29.3, and the slack would have kept it where Word moves it.
            var gap = atRegionTop ? 0 : lastAfter;
            if (!atRegionTop &&
                y + gap + separatorLine.Height + separatorAfter + FirstEndnoteLineHeight() > contentBottom)
            {
                AdvanceColumnOrPage();
                gap = 0;
            }

            y += gap;
            items.Add(SeparatorRule(separator, separatorLine, ColumnLeft, y, Math.Min(separatorWidthPoints, columnWidth)));
            y += separatorLine.Height + separatorAfter;
            atRegionTop = false;
            lastAfter = 0;
            lastContextual = false;
            lastStyleId = null;
            lastIsParagraph = false;
            // The separator parts the notes from the body, so nothing is kept across it.
            keptBefore = false;

            foreach (var id in citedEndnotes)
            {
                if (!notes.Endnotes.TryGetValue(id, out var elements))
                {
                    continue;
                }

                foreach (var element in elements)
                {
                    switch (element)
                    {
                        case ParagraphElement paragraph:
                            PlaceParagraph(paragraph);
                            break;
                        case TableElement table:
                            PlaceTable(table);
                            break;
                    }
                }
            }
        }

        float FirstEndnoteLineHeight()
        {
            foreach (var id in citedEndnotes)
            {
                if (notes!.Endnotes.TryGetValue(id, out var elements) &&
                    elements.OfType<ParagraphElement>().FirstOrDefault() is { } paragraph)
                {
                    var lines = measurer.LayoutLineContents(paragraph, columnWidth);
                    return (float) paragraph.Properties.SpacingBeforePoints + (lines.Count > 0 ? lines[0].Height : 0);
                }
            }

            return 0;
        }

        // Sets the body's top for the page being opened from the header that page will show: the
        // section's first-page header on a title page, the even header on an even page of a document
        // that keeps both, the default otherwise (SelectVariant, as the bands themselves are picked).
        void ReserveHeader(bool sectionFirst)
        {
            var header = SelectVariant(current, sectionFirst, bodies.Count + 1, isHeader: true);
            var footer = SelectVariant(current, sectionFirst, bodies.Count + 1, isHeader: false);
            contentTop = HeaderReservedTop(current, header);
            pageContentBottom = FooterReservedBottom(current, footer);
            contentHeight = pageContentBottom - contentTop;

            // A float's exclusion belongs to the page it was anchored on; the new page starts with those
            // of its header and footer alone.
            obstacles.Clear();
            AddBandObstacles(header, isFooter: false);
            AddBandObstacles(footer, isFooter: true);
        }

        // The body's text goes round a header's or a footer's text frame, or a picture or shape anchored there
        // that wraps, where it reaches into the body, as it goes round one of its own (Word-probed 2026-12-25,
        // a five-line frame and a 100 by 60pt picture in a one-line header, a picture and a shape 70pt above a
        // footer's line).
        void AddBandObstacles(HeaderFooterContent? band, bool isFooter)
        {
            if (band?.Elements.Any(_ => _ is PositionedFrameElement or ParagraphElement {Wraps: not null}) != true)
            {
                return;
            }

            var top = isFooter ? (float) (current.HeightPoints - current.FooterDistance) - BandHeight(band.Elements, current, isFooter: true) : (float) current.HeaderDistance;
            LayoutBand(band.Elements, top, current, bodies.Count % 2 == 0, forBody: obstacles);
        }

        // Where the body starts. A positive w:top margin is a MINIMUM (ECMA-376 §17.6.11): a header whose
        // content, laid out from the header distance, reaches past the margin pushes the body down to clear
        // it. A negative w:top (TopMarginIsAbsolute) pins the body at the margin and lets the header overlap
        // instead. The header is the one the page shows (ReserveHeader). A header TABLE counts toward that
        // height exactly as a paragraph does, as LayoutBand stacks the two (a banner header's shaded table).
        float HeaderReservedTop(PageSettings settings, HeaderFooterContent? content)
        {
            var marginTop = (float) settings.MarginTop;
            if (settings.TopMarginIsAbsolute || content == null)
            {
                return marginTop;
            }

            return Math.Max(marginTop, (float) settings.HeaderDistance + BandHeight(content.Elements, settings, isFooter: false));
        }

        // Where the body stops: the bottom margin, or the footer's top where the footer, laid up from the
        // footer distance, reaches above the margin — the counterpart of HeaderReservedTop, with a
        // negative w:bottom (BottomMarginIsAbsolute) pinning the body at the margin. XPS-read on
        // _probe_hdrspace and _probe_ftrstep (2026-11-25, 12pt Times New Roman lines on a Letter page
        // with 1in margins and a 0.5in footer distance): an eight-line footer stopped the body at line
        // 41 where the margin alone allows 46, and a one-line footer with space after stepped a point at
        // a time moved the body's last line from 44 to 43 between 63pt and 64pt — exactly where the
        // footer's top crosses line 44's foot, so nothing stands between the two. Space before and
        // between the footer's paragraphs counts as space after does (60pt before cut the body to 44 too).
        float FooterReservedBottom(PageSettings settings, HeaderFooterContent? content)
        {
            var marginBottom = (float) (settings.HeightPoints - settings.MarginBottom - settings.FillAllowancePoints);
            if (settings.BottomMarginIsAbsolute || content == null)
            {
                return marginBottom;
            }

            return Math.Min(marginBottom, (float) (settings.HeightPoints - settings.FooterDistance) - BandHeight(content.Elements, settings, isFooter: true));
        }

        static float BandWidth(PageSettings settings) =>
            (float) (settings.WidthPoints - settings.MarginLeft - settings.MarginRight);

        // How tall a header or footer stands: every paragraph and table, with the space between them as
        // LayoutBand keeps it, the first one's space before and the last one's space after. An empty
        // paragraph's space after counts too, though a table cell drops an empty
        // paragraph's (MeasureParagraphHeightWithWidth). Word-probed on wedding/01's header, a lone empty
        // paragraph (_probe_hdrafter_*): its space after at 24pt and at 48pt put the body's first baseline
        // at 54.12pt and 78.14pt, 24pt apart, and a paragraph holding "X" at 48pt put it at 78.14pt too —
        // the corpus case is that header's 6pt, which held wedding/01's whole page 6pt high. And again on
        // _probe_hdrspace (2026-11-25): a header's last paragraph's space after, an empty last paragraph's,
        // its first paragraph's space before and a header table all pushed the body down by exactly
        // their height. A header TABLE counts toward the height exactly as a paragraph does, as LayoutBand
        // stacks the two (a banner header's shaded table).
        //
        // A text frame takes no room, but the band's text stands round it, so a band that has one is laid out
        // to be measured, a footer at the place its height without the frame gives it.
        float BandHeight(IReadOnlyList<DocumentElement> elements, PageSettings settings, bool isFooter)
        {
            var width = BandWidth(settings);
            var height = 0f;
            var above = default(SpaceAbove);
            foreach (var element in elements)
            {
                if (element is ParagraphElement paragraph)
                {
                    var (after, before) = above.Between(paragraph.Properties);
                    height += after + before + measurer.LayoutParagraphForMeasurement(paragraph, width).Sum();
                    above = SpaceAbove.Paragraph(paragraph.Properties);
                }
                else if (element is TableElement table)
                {
                    height += above.BeforeTable(table) + NestedTableHeight(table, width);
                    above = default;
                }
                else if (element is WordArtElement wordArt)
                {
                    var host = WordArtParagraph(wordArt);
                    var (after, before) = above.Between(host);
                    height += after + before + WordArtLine(wordArt).Height;
                    above = SpaceAbove.Paragraph(host);
                }
            }

            // A line under a frame, or beside or under a drawing, stands lower than the lines alone would say.
            // Word-probed 2026-12-25: a 40pt topAndBottom picture over a header's line put the body under that line.
            height += above.After;
            if (!elements.Any(_ => _ is PositionedFrameElement or ParagraphElement {Wraps: not null}))
            {
                return height;
            }

            var top = isFooter ? (float) (settings.HeightPoints - settings.FooterDistance) - height : (float) settings.HeaderDistance;
            return LayoutBand(elements, top, settings, isOddPage: true).Height;
        }

        // A section break. A continuous break keeps the same page; when it switches column count the new
        // columns begin at the break point (below a full-width masthead), so the section flows down from the
        // current cursor rather than the page top. Every other kind starts the new section on a fresh page —
        // finishing the current page unless it is already empty at its top — and adopts the new section's
        // geometry. Even/odd breaks additionally insert a blank filler page when the next page's parity is
        // wrong, as Word does.
        void ApplySectionBreak(SectionBreakElement sectionBreak)
        {
            // A multi-column section that a CONTINUOUS break ends has its last page's columns balanced to
            // equal heights, as Word does. Any other ending leaves them newspaper-flowed — the document's
            // end, and a next-page, even-page or odd-page break alike. Word-probed (_probe_balance, nine
            // 36pt lines in three columns): continuous 3/3/3, into one column or into three again, and on
            // the spill page of a section that overflowed its first; next-page, even-page and odd-page all
            // nine in column 1. Runs before the geometry switch, on the columns just laid.
            if (columnCount > 1 &&
                sectionBreak.BreakType == SectionBreakType.Continuous)
            {
                BalanceCurrentColumns();
            }

            if (sectionBreak.BreakType == SectionBreakType.Continuous)
            {
                if (sectionBreak.NewSectionSettings is { } next)
                {
                    pageMixesSections |= items.Count > 0;
                    verticalAlignment = next.VerticalAlignment;

                    // A continuous section's restart numbers the page after this one (pageRestartAfter).
                    if (next.PageNumberStart is { } restart)
                    {
                        pageRestartAfter = restart;
                    }
                }

                // The page the break lands on keeps the top and bottom margins it started with; the new
                // section's page setup governs from the NEXT page (FinishPage adopts it). Word-probed
                // (_probe_contmargin, 1in and 4in bottoms both ways round): the first page fills to the FIRST
                // section's bottom, so image_wrap_square's two-column tail runs to its opening 0.5in margin.
                //
                // Otherwise a single-column break into one column is a flow no-op. A new column count adopts
                // the new columns now, anchored at the break point; an overflow resets them to the next
                // page's top (FinishPage). A section that ENDS in columns anchors the next the same way even
                // at the same count, under the balanced block (_probe_balance E: the new section's first line
                // in column 1 under the 3/3/3 block). The anchor is the lowest column's bottom. Page size
                // stays: Word makes a page-size change a next-page break.
                if (sectionBreak.NewSectionSettings is { } continuous)
                {
                    pendingSettings = continuous;
                    var newColumnCount = Math.Max(1, continuous.ColumnCount);
                    if (newColumnCount != columnCount || columnCount > 1)
                    {
                        var breakY = y;
                        if (columnCount > 1)
                        {
                            foreach (var item in items)
                            {
                                if (item.Y >= columnTop - 0.01f)
                                {
                                    breakY = Math.Max(breakY, item.Y + item.Height);
                                }
                            }
                        }

                        if (newColumnCount != columnCount)
                        {
                            var (pageTop, pageBottom, pageHeight) = (contentTop, pageContentBottom, contentHeight);
                            ApplyGeometry(continuous);
                            (contentTop, pageContentBottom, contentHeight) = (pageTop, pageBottom, pageHeight);
                            RefreshContentBottom();
                            pageRegions.Add(new(breakY, continuous));
                        }

                        columnTop = breakY;
                        y = breakY;
                        currentColumn = 0;
                        atRegionTop = true;
                        lastAfter = 0;
                    }
                }

                return;
            }

            // A float still waiting for a visible line to name its page belongs to the section this break
            // closes: what follows the break is another section's, on another page. A page-anchored floating
            // table whose anchor is the empty paragraph carrying the break waited past it, onto the next
            // section's first page and over its text (a landscape page's table on the portrait page after).
            ResolvePendingFloats();

            if (!AtPageTop)
            {
                FinishPage(false);
            }

            if (sectionBreak.BreakType is SectionBreakType.EvenPage or SectionBreakType.OddPage)
            {
                var wantEven = sectionBreak.BreakType == SectionBreakType.EvenPage;
                if (bodies.Count % 2 == 0 == wantEven)
                {
                    // The next page (bodies.Count + 1) would have the wrong parity, so emit the current empty
                    // page as a deliberate blank and move on — Word inserts that filler page.
                    currentPageExplicit = true;
                    FinishPage(false);
                }
            }

            if (sectionBreak.NewSectionSettings is { } settings)
            {
                // A section restarting its page numbers at a parity the next physical page does not have
                // gets a bare filler page first, when the document keeps separate even and odd bands —
                // Word's duplex rule (_probe_sect_b: a start=1 section reached on page 4 opens on page 5
                // behind a page with no band at all; _probe_sect_c, the same document without
                // w:evenAndOddHeaders, has no filler).
                if (Bands(settings).EvenAndOddHeaders &&
                    settings.PageNumberStart is { } start &&
                    start % 2 != (bodies.Count + 1) % 2)
                {
                    currentPageExplicit = true;
                    currentPageFiller = true;
                    FinishPage(false);
                }

                ApplyGeometry(settings);
                pendingSettings = null;
                verticalAlignment = settings.VerticalAlignment;
            }

            // The page is its section's first whether or not the break brought new geometry (it is
            // flagged so below), so it is the first-page header its body has to clear.
            ReserveHeader(sectionFirst: true);
            RefreshContentBottom();
            y = contentTop;
            columnTop = contentTop;

            // w:lnNumType restart="newSection" numbers each section from Start again; "continuous"
            // carries the count across, and "newPage" resets in FinishPage anyway.
            if (current.LineNumbers is {Restart: LineNumberRestart.NewSection})
            {
                lineNumberCount = 0;
            }

            // The page this break started keeps a leading paragraph's spacing-before (see the field).
            currentPageSectionStart = true;
            pageStartsSection = true;

            // The page is this section's from its top. Whatever a continuous break did on it while it
            // was still empty — the break that started it left the page where it was — is superseded.
            pageStarted = current;
            pageRegions = [];
            pageRestartAfter = null;
        }

        // Redistributes the current page's multi-column content into equal-height columns, the way Word
        // balances a multi-column section that a continuous break terminates. The column region is everything
        // placed at or below columnTop (a full-width masthead above it stays put); the lines flow in reading
        // order, so filling each column to the average height (total / columns) and advancing left to right
        // reproduces Word's even split — six items across three columns become two, two, two. Only plain
        // text lines are balanced; a region carrying a table, shading or a border box is left newspaper-
        // flowed (those move as coupled groups). Leaves the cursor at the tallest column's
        // bottom so the following content clears the balanced block.
        void BalanceCurrentColumns()
        {
            var regionStart = items.FindIndex(_ => _.Y >= columnTop - 0.01f);
            if (regionStart < 0)
            {
                return;
            }

            var count = items.Count - regionStart;
            if (count == 0)
            {
                return;
            }

            var lines = new PlacedLine[count];
            for (var offset = 0; offset < count; offset++)
            {
                if (items[regionStart + offset] is not PlacedLine line)
                {
                    return;
                }

                lines[offset] = line;
            }

            var totalHeight = 0f;
            foreach (var line in lines)
            {
                totalHeight += line.Height;
            }

            var target = totalHeight / columnCount;
            var rebalanced = new List<PlacedItem>(count);
            var column = 0;
            var columnY = columnTop;
            var maxBottom = columnTop;
            var columnStride = columnWidth + columnSpacing;
            foreach (var line in lines)
            {
                var usedInColumn = columnY - columnTop;
                if (column < columnCount - 1 &&
                    usedInColumn > 0 &&
                    usedInColumn + line.Height > target + 0.01f)
                {
                    column++;
                    columnY = columnTop;
                }

                var oldColumn = (int) ((line.X - fullContentLeft) / columnStride);
                rebalanced.Add(ShiftLine(line, (column - oldColumn) * columnStride, columnY - line.Y));
                columnY += line.Height;
                maxBottom = Math.Max(maxBottom, columnY);
            }

            items.RemoveRange(regionStart, count);
            items.AddRange(rebalanced);
            y = maxBottom;
            currentColumn = column;
            atRegionTop = false;
        }

        // The flow as steps (Fragmenter.Steps). Everything it knows between two of them is in this
        // instance, so nothing is lost by the thread going elsewhere meanwhile.
        public IEnumerable<LaidOutDocument?> Run(IReadOnlyList<DocumentElement> elements)
        {
            // The body starts below whatever the FIRST page's header variant reserves — a different question
            // from ApplyGeometry's, which adopts a later section's plain header. Read off `current` rather
            // than the primary-constructor `page` (the same settings at this point): taking the parameter
            // captures it into the type while a field initializer also uses it, which is CS9124.
            ReserveHeader(sectionFirst: true);
            contentBottom = pageContentBottom;
            columnTop = contentTop;
            y = contentTop;

            int? stoppedAt = null;
            for (var index = 0; index < elements.Count; index++)
            {
                // The caller reads no page past this one, which is finished: the rest is not placed,
                // and the page in progress ends the document.
                if (LastPage is { } last &&
                    bodies.Count >= last)
                {
                    stoppedAt = index;
                    break;
                }

                var element = elements[index];

                // On the sheet and not on the paper (DocumentElement.NotPrinted): a page has no place
                // for it.
                if (element.NotPrinted)
                {
                    continue;
                }

                // Anything but another flow paragraph ends an open border run — a table, a rule, a break.
                // Out-of-flow floats are exempt: they take no flow space, so they cannot come between two
                // members of a run the way a table can.
                if (element is not (ParagraphElement or
                    ContentControlElement or
                    FloatingImageElement or
                    FloatingShapeElement or
                    FloatingWordArtElement))
                {
                    FlushBorderRun();
                }

                // What the element keeps with may be a table, which KeepAfter below measures whole:
                // measured here first, a step to a row.
                foreach (var _ in KeptTableSteps(elements, index))
                {
                    yield return null;
                }

                switch (element)
                {
                    case PageBreakElement:
                        // A page break starts a page even at the top of one, so N consecutive breaks yield
                        // N blank pages (ledger experiment 18); the page is marked explicit so it survives
                        // FinishPage's keep test. It resets to the first column.
                        FinishPage(nextPageExplicit: true);
                        break;

                    case ColumnBreakElement:
                        // Move to the next column, or a new page from the last column — a page of its
                        // own even when the break stands at the top of one, as a page break's does.
                        // XPS-read on _probe_colbreak (2026-11-25, compatibility modes 12 and 15): a
                        // single-column section opening with a column break left its first page blank
                        // and set its text on the next; two breaks in a row left one blank page between.
                        if (currentColumn == columnCount - 1)
                        {
                            currentPageExplicit = true;
                        }

                        AdvanceColumnOrPage();
                        break;

                    case SectionBreakElement sectionBreak:
                        // Under w:endnotePr/w:pos="sectEnd" the section's endnotes close it, under its last
                        // line, before the break (_probe_en_sect: section one's two notes on its own page,
                        // section two's one on the next, each 31.68pt under the last body baseline).
                        if (notes is {EndnotesAtSectionEnd: true})
                        {
                            PlaceEndnotes();
                            citedEndnotes.Clear();
                        }

                        // A continuous break keeps the same page — switching column count starts the new
                        // columns at the break point; every other kind starts the new section on a fresh page
                        // at the new geometry, inserting an even/odd parity filler page when needed.
                        ApplySectionBreak(sectionBreak);
                        break;

                    case ParagraphElement paragraph when IsNextPageSectionMark(elements, index, paragraph):
                        // An empty mark paragraph holds only the break, and a section's endnotes stand
                        // before it, straight under the section's text (_probe_en_sect: section one's
                        // first note 31.68pt under its last baseline, as section two's, which has none)
                        if (notes is {EndnotesAtSectionEnd: true})
                        {
                            PlaceEndnotes();
                            citedEndnotes.Clear();
                        }

                        PlaceSectionMark(paragraph, KeepAfter(elements, index), ClosingBorderReserve(elements, index), SpaceAboveNotes(elements, index));
                        break;

                    case ParagraphElement paragraph when HoldsDropCap(elements, index, paragraph):
                        pendingDropCap = paragraph;
                        break;

                    case ParagraphElement paragraph:
                        PlaceParagraph(paragraph, KeepAfter(elements, index), ClosingBorderReserve(elements, index), SpaceAboveNotes(elements, index));
                        break;

                    // A block-level content control renders as its synthetic paragraph (the parser resolved
                    // its value — checkbox glyph, dropdown selection, formatted date, plain text — into runs).
                    case ContentControlElement {CellParagraph: { } controlParagraph}:
                        PlaceParagraph(controlParagraph, KeepAfter(elements, index), ClosingBorderReserve(elements, index), SpaceAboveNotes(elements, index));
                        break;

                    case TableElement {Properties.IsFloating: true} table:
                        PlaceFloatingTable(table);
                        break;

                    // A table's pages are let go as its rows leave them, not at its end: no row reaches
                    // back to a page a break has finished, and a sheet's drawings are hung on each page
                    // as the grid finishes it.
                    case TableElement {Properties.IsSheetGrid: true} sheet when bodyFloats.Count > floatRunStart:
                        foreach (var _ in PlaceSheetUnderFloatsSteps(sheet, KeepAfter(elements, index)))
                        {
                            ReleaseFinishedPages();
                            yield return null;
                        }

                        break;

                    case TableElement table:
                        foreach (var _ in PlaceTableSteps(table, KeepAfter(elements, index)))
                        {
                            ReleaseFinishedPages();
                            yield return null;
                        }

                        break;

                    case FloatingImageElement image when IsDrawable(image):
                        EmitBodyFloat(image, image.VerticalAnchor, image.AnchorParagraph);
                        break;

                    // An image-filled shape (a full-bleed background photo) paints as a plain image — the shape
                    // painter skips image fills. It carries the shape's rotation and flip; a shape image has no
                    // source crop or clip geometry of its own.
                    case FloatingShapeElement {ImageData.Length: > 0} shape when shape.ImageContentType != "image/svg+xml":
                        EmitBodyFloat(shape, shape.VerticalAnchor, shape.AnchorParagraph);
                        break;

                    case FloatingShapeElement {ImageData: null} shape when shape.HasFill || shape.LineColorHex != null:
                        EmitBodyFloat(shape, shape.VerticalAnchor, shape.AnchorParagraph);
                        break;

                    // A box the text wraps round is placed as one it does not. Until 2026-11-10 only wrap-none
                    // boxes were placed — every body text box of the corpus is one — and a square-wrapped box
                    // was dropped whole, its text with it (WordProbe's text-box fixture).
                    case FloatingTextBoxElement textBox:
                        EmitBodyFloat(textBox, textBox.VerticalAnchor, textBox.AnchorParagraph);
                        break;

                    case FloatingChartElement chart:
                        EmitBodyFloat(chart, chart.VerticalAnchor, chart.AnchorParagraph);
                        break;

                    case WordArtElement wordArt:
                        PlaceWordArt(wordArt);
                        break;

                    // Floating WordArt is absolutely positioned (no box chrome), like the other body floats —
                    // it takes no flow space.
                    case FloatingWordArtElement floatingWordArt:
                        PlaceFloatingWordArt(floatingWordArt);
                        break;

                    case PositionedFrameElement frame:
                        PlaceFrame(frame, NextFlowParagraph(elements, index));
                        break;

                    // An HTML <hr>: a 0.75pt gray line at the middle of a 6pt slot across the content width.
                    case HorizontalRuleElement:
                        EnsureSpaceFor(6);
                        items.Add(
                            new PlacedBorder(
                                ColumnLeft,
                                y + 3,
                                columnWidth,
                                0,
                                new()
                                {
                                    Top = new()
                                    {
                                        IsVisible = true,
                                        WidthPoints = 0.75,
                                        ColorHex = "A0A0A0"
                                    }
                                }));
                        y += 6;
                        atRegionTop = false;
                        lastAfter = 0;
                        break;
                }

                // Content that takes no flow space sits between two elements without parting them, so it
                // leaves the keep across the boundary as it found it.
                if (TakesFlowSpace(element))
                {
                    keptBefore = KeepsWithNext(element);
                }

                // The floats emitted since the last thing that is not one: what leads a sheet's grid
                // (PlaceSheetUnderFloats).
                if (element is not (FloatingImageElement or FloatingShapeElement or FloatingTextBoxElement or FloatingWordArtElement or FloatingChartElement))
                {
                    floatRunStart = bodyFloats.Count;
                }

                ReleaseFinishedPages();
                yield return null;
            }

            // The body ended, so close the last border run before the trailing floats append — the box
            // belongs under them, not over them.
            FlushBorderRun();

            // The cited endnotes follow the body as flow.
            PlaceEndnotes();

            // A deferred anchored float whose anchor paragraph never reached PlaceParagraph (lifted into
            // a positioned frame, or suppressed) settles at the cursor — the pre-deferral behaviour.
            foreach (var orphanedFloats in anchorDeferredFloats.Values)
            {
                foreach (var orphaned in orphanedFloats)
                {
                    EmitBodyFloatAt(orphaned, y);
                }
            }

            anchorDeferredFloats.Clear();

            // Any float still deferred had no visible content after it — settle it on the in-progress final
            // page before that page is emitted.
            ResolvePendingFloats();

            // Emit the trailing page. At the document end anything placed keeps it — Word renders the page a
            // final empty paragraph overflows onto (see FinishPage).
            FinishPage(false);

            // A footnote still spilling past the last body page continues onto pages of its own.
            while (pendingNoteRows.Count > 0 || NoteAreaHeight(0) > 0)
            {
                FinishPage(false);
            }

            yield return new(AssemblePages())
            {
                StoppedAt = stoppedAt
            };
        }

        // Emits the in-progress page and starts a fresh one at its first column. A page is kept when
        // anything was placed on it, when it is a deliberate blank left by an explicit break (Word does
        // not absorb those), or when it is the only page.
        void FinishPage(bool nextPageExplicit)
        {
            // The page ends the open border run — and the box has to reach items before they are handed to
            // the page below.
            FlushBorderRun();

            // Before the note areas join the items: a page carrying notes has no slack to align with.
            AlignPage();
            pageMixesSections = false;

            // The page's footnote areas land at its bottom, on the body's own item list.
            EmitNoteAreas();

            // Only the body is stored here; the bands are assembled once the page count is known, so a
            // NUMPAGES field can resolve.
            //
            // A page holding only empty paragraphs is kept like any other: Word renders the page a trailing
            // empty paragraph overflows onto (_probe_trail2_flowblank), and mid-document too — an empty
            // paragraph overflowing ahead of a page break, a page-break-before paragraph or another empty
            // paragraph carrying a section break gets a page of its own (_probe_sbo2 / _sbo3 / _sbo4). The
            // one exception is the empty paragraph carrying a next-page section break itself, which takes
            // no page when it overflows (_probe_sbo1) — see PlaceSectionMark.
            CentreVertically();

            if (items.Count > 0 || currentPageExplicit || bodies.Count == 0)
            {
                bodies.Add(new(
                    items,
                    current,
                    pageStarted,
                    pageRegions,
                    pageStartsSection &&
                    !currentPageFiller,
                    currentPageFiller,
                    pageRestartAfter));
                pageStartsSection = false;
                OnPage?.Invoke(bodies.Count);
            }

            currentPageFiller = false;

            // A continuous break on the page just finished hands the next page its section's margins.
            if (pendingSettings != null)
            {
                ApplyGeometry(pendingSettings);
                pendingSettings = null;
            }

            // The page now opening starts in the section in force here: the one a continuous break on
            // the page just finished led into, or else the one that page was in. It starts in that
            // section's columns, and any restart a continuous break carried is now spent.
            pageStarted = current;
            pageRegions = [];
            pageRestartAfter = null;

            // The page now opening carries on its section, so the header it shows is the even or the
            // default one, and that is the header its body has to clear.
            ReserveHeader(sectionFirst: false);

            items = [];
            currentColumn = 0;
            y = contentTop;
            columnTop = contentTop;
            atRegionTop = true;
            pageCarriedAfter = lastAfter;
            lastAfter = 0;
            currentPageExplicit = nextPageExplicit;
            currentPageSectionStart = false;

            // w:lnNumType restart="newPage" (the OOXML default) numbers each page from Start again.
            if (current.LineNumbers is {Restart: LineNumberRestart.NewPage})
            {
                lineNumberCount = 0;
            }

            // Fresh footnote areas, then any note spilling from the page just finished opens the first
            // column's area before the body flows.
            noteAreas = new NoteArea?[Math.Max(columnCount, noteAreas.Length)];
            Array.Clear(columnBottoms);
            contentBottom = pageContentBottom;
            PullPendingNotes();
        }

        // Drops the page's content into the middle of the margin band, for a sheet that asked to be centred
        // down the page (printOptions/@verticalCentered). It runs at page close, the first moment the slack
        // is known. The BODY's extent (the grid) is measured and the floats move with it, since a sheet's
        // drawings anchor to its cells. Centred between the MARGINS, not on the paper: org-charts-visual's
        // 0.5in top / 1in bottom gives Excel gaps of 305px and 351px at 96 DPI, 46px apart.
        //
        // Excel centres each page independently, so a full page stays put and the short last one is
        // centred (_probe_vcenter_*, 30pt rows: 6 rows at gaps 446/430, 24 at 136/120, and page 2 of a
        // 33-row sheet at 429/413 on a 1056px page).
        void CentreVertically()
        {
            if (!current.VerticallyCentered || items.Count == 0)
            {
                return;
            }

            var top = float.MaxValue;
            var bottom = float.MinValue;
            foreach (var item in items)
            {
                top = Math.Min(top, item.Y);
                bottom = Math.Max(bottom, item.Y + item.Height);
            }

            var offset = (contentBottom - bottom - (top - contentTop)) / 2;
            if (offset <= 0.01f)
            {
                return;
            }

            for (var index = 0; index < items.Count; index++)
            {
                items[index] = ShiftItem(items[index], offset);
            }

            var pageIndex = bodies.Count;
            for (var index = 0; index < bodyFloats.Count; index++)
            {
                if (bodyFloats[index].Page == pageIndex)
                {
                    bodyFloats[index] = bodyFloats[index] with
                    {
                        Item = ShiftItem(bodyFloats[index].Item, offset)
                    };
                }
            }
        }

        // Applies the section's w:vAlign to the page being closed. Word-probed (_probe_valign, _valign2,
        // _valign3 — 24pt lines on a Letter page with a 1in top and 3in bottom margin, read off the XPS):
        //
        //   - The extent runs from the band top to the LOWEST thing on the page — text, the last paragraph's
        //     space-after, and every float, behind-text ones included; the first paragraph's space-before
        //     counts through the top. A float above the text adds nothing (a box at y=10); one below it
        //     does (a box at y=450 cut the slack to 54pt).
        //   - center moves everything down by half the slack, bottom by all of it, floats included.
        //   - both (Justified) splits the slack equally between UNITS: a paragraph's lines stay together,
        //     but every paragraph and every table row is its own unit, so a table comes apart row by row
        //     (four gaps of 37.6pt on D; five of 57.6pt round a table on Q1). One unit leaves the page as is.
        //   - Every page of the section is aligned on its own, full ones included (a 14-line page moved by
        //     its 14.3pt of spare), and a page ended by a page break or the document end is no exception.
        //   - A page with a footnote does not move: its note area reaches the bottom margin.
        //   - A page carrying two sections (a continuous break) is top-aligned, whichever section asked.
        //
        // Justified is left top-aligned in a multi-column section, which is unprobed. Floats follow the
        // unit whose top is nearest above theirs; Word ties a paragraph float's anchor paragraph to the
        // paragraph it overlaps instead (_probe_valign3 Q2), which this does not model.
        void AlignPage()
        {
            if (verticalAlignment == PageVerticalAlignment.Top || pageMixesSections || items.Count == 0 ||
                noteAreas.Any(_ => _ is {Rows.Count: > 0}))
            {
                return;
            }

            var pageIndex = bodies.Count;
            var bottom = paragraphOpen ? y : y + lastAfter;
            foreach (var item in items)
            {
                bottom = Math.Max(bottom, item.Y + item.Height);
            }

            foreach (var (floatPage, item, _, _) in bodyFloats)
            {
                if (floatPage == pageIndex)
                {
                    bottom = Math.Max(bottom, item.Y + item.Height);
                }
            }

            var slack = pageContentBottom - bottom;
            if (slack <= 0.01f)
            {
                return;
            }

            if (verticalAlignment == PageVerticalAlignment.Justified)
            {
                if (columnCount == 1)
                {
                    JustifyPage(slack, pageIndex);
                }

                return;
            }

            var offset = slack;
            if (verticalAlignment == PageVerticalAlignment.Center)
            {
                offset /= 2;
            }

            for (var index = 0; index < items.Count; index++)
            {
                items[index] = ShiftItem(items[index], offset);
            }

            for (var index = 0; index < bodyFloats.Count; index++)
            {
                if (bodyFloats[index].Page == pageIndex)
                {
                    bodyFloats[index] = bodyFloats[index] with
                    {
                        Item = ShiftItem(bodyFloats[index].Item, offset)
                    };
                }
            }
        }

        // w:vAlign="both": the page's slack shared equally between its units — each paragraph's lines, each
        // table row. Anything else (a border box, shading, a shape) spans the units it overlaps and welds
        // them into one, so a bordered group moves as a block rather than tearing its box.
        void JustifyPage(float slack, int pageIndex)
        {
            var units = new List<(float Top, float Bottom)>();
            var unitOf = new int[items.Count];
            var paragraphUnits = new Dictionary<ParagraphElement, int>(ReferenceEqualityComparer.Instance);
            for (var index = 0; index < items.Count; index++)
            {
                var item = items[index];
                unitOf[index] = -1;
                if (item is PlacedLine line)
                {
                    if (paragraphUnits.TryGetValue(line.Paragraph, out var existing))
                    {
                        units[existing] = (Math.Min(units[existing].Top, line.Y), Math.Max(units[existing].Bottom, line.Y + line.Height));
                        unitOf[index] = existing;
                        continue;
                    }

                    paragraphUnits[line.Paragraph] = units.Count;
                }
                else if (item is not PlacedTableRow)
                {
                    continue;
                }

                unitOf[index] = units.Count;
                units.Add((item.Y, item.Y + item.Height));
            }

            // Units in page order, then welded wherever another item bridges two of them.
            var order = Enumerable.Range(0, units.Count).OrderBy(_ => units[_].Top).ToArray();
            var rank = new int[units.Count];
            for (var position = 0; position < order.Length; position++)
            {
                rank[order[position]] = position;
            }

            // A unit joins the group before it when welded to it. An item that is not a unit moves with the
            // first unit it overlaps — a border box starts above its first line, by its padding.
            var welded = new bool[units.Count];
            var firstOverlap = new int[items.Count];
            for (var index = 0; index < items.Count; index++)
            {
                firstOverlap[index] = -1;
                if (unitOf[index] >= 0)
                {
                    continue;
                }

                var item = items[index];
                ref var first = ref firstOverlap[index];
                for (var position = 0; position < order.Length; position++)
                {
                    var unit = units[order[position]];
                    if (unit.Top < item.Y + item.Height - 0.01f &&
                        unit.Bottom > item.Y + 0.01f)
                    {
                        if (first < 0)
                        {
                            first = position;
                        }
                        else
                        {
                            welded[position] = true;
                        }
                    }
                }
            }

            var groupOfRank = new int[order.Length];
            var groups = 0;
            for (var position = 0; position < order.Length; position++)
            {
                if (position > 0 &&
                    !welded[position])
                {
                    groups++;
                }

                groupOfRank[position] = groups;
            }

            // groups is now the count of gaps between groups.
            if (groups == 0)
            {
                return;
            }

            var step = slack / groups;

            float ShiftAt(float top)
            {
                // The group of the last unit starting at or above this top; the first when none does.
                var group = 0;
                for (var position = 0; position < order.Length; position++)
                {
                    if (units[order[position]].Top <= top + 0.01f)
                    {
                        group = groupOfRank[position];
                    }
                }

                return group * step;
            }

            for (var index = 0; index < items.Count; index++)
            {
                float dy;
                if (unitOf[index] >= 0)
                {
                    dy = groupOfRank[rank[unitOf[index]]] * step;
                }
                else if (firstOverlap[index] >= 0)
                {
                    dy = groupOfRank[firstOverlap[index]] * step;
                }
                else
                {
                    dy = ShiftAt(items[index].Y);
                }

                if (dy > 0)
                {
                    items[index] = ShiftItem(items[index], dy);
                }
            }

            for (var index = 0; index < bodyFloats.Count; index++)
            {
                if (bodyFloats[index].Page == pageIndex)
                {
                    var dy = ShiftAt(bodyFloats[index].Item.Y);
                    if (dy > 0)
                    {
                        bodyFloats[index] =
                            bodyFloats[index] with
                            {
                                Item = ShiftItem(bodyFloats[index].Item, dy)
                            };
                    }
                }
            }
        }

        static PlacedItem ShiftItem(PlacedItem item, float dy) =>
            ShiftItem(item, 0, dy);

        // Moves any placed item over the page, recursing into the kinds that carry absolute coordinates of
        // their own: a line's runs, inline images and baseline (ShiftLine), a table row's cells, the content
        // inside them and the gaps round them, and what a group or a clip holds. Everything else is a plain
        // box, so shifting X and Y on the record is the whole job — a run carries no Y at all, being drawn at
        // its line's baseline.
        public static PlacedItem ShiftItem(PlacedItem item, float dx, float dy) =>
            item switch
            {
                PlacedLine line => ShiftLine(line, dx, dy),
                PlacedTableRow row => row with
                {
                    X = row.X + dx,
                    Y = row.Y + dy,
                    Gaps =
                    [
                        .. row.Gaps.Select(gap => gap with
                        {
                            X = gap.X + dx,
                            Y = gap.Y + dy
                        })
                    ],
                    Fills = [.. row.Fills.Select(inner => ShiftItem(inner, dy))],
                    Cells =
                    [
                        .. row.Cells.Select(cell => cell with
                        {
                            X = cell.X + dx,
                            Y = cell.Y + dy,
                            Content = [.. cell.Content.Select(inner => ShiftItem(inner, dx, dy))],
                            Floats = [.. cell.Floats.Select(inner => ShiftItem(inner, dx, dy))]
                        })
                    ]
                },
                // A rotated group's items sit in its unrotated box, so they move with it.
                PlacedRotatedGroup group => group with
                {
                    X = group.X + dx,
                    Y = group.Y + dy,
                    Items = [.. group.Items.Select(inner => ShiftItem(inner, dx, dy))]
                },
                // A clip moves with what it clips.
                PlacedClipGroup clip => clip with
                {
                    X = clip.X + dx,
                    Y = clip.Y + dy,
                    Items = [.. clip.Items.Select(_ => ShiftItem(_, dx, dy))]
                },
                _ => item with
                {
                    X = item.X + dx,
                    Y = item.Y + dy
                }
            };

        // A drop cap (w:framePr/@w:dropCap) is a paragraph of its own, the capital, framed, that the
        // paragraph after it wraps round. It is held for that paragraph, which draws it (PlaceParagraph).
        // One with no paragraph after it to drop into is placed as the paragraph it is. The drawings anchored in
        // that paragraph stand between the two.
        static bool HoldsDropCap(IReadOnlyList<DocumentElement> elements, int index, ParagraphElement paragraph)
        {
            if (paragraph.Properties.DropCap == DropCapPosition.None)
            {
                return false;
            }

            var next = index + 1;
            while (next < elements.Count &&
                   elements[next] is FloatingImageElement or FloatingShapeElement or FloatingTextBoxElement or FloatingWordArtElement or FloatingChartElement)
            {
                next++;
            }

            return next < elements.Count &&
                   elements[next] is ParagraphElement {Properties.DropCap: DropCapPosition.None};
        }

        // The empty paragraph that carries a next-page (or even/odd-page) section break: the parser emits it
        // directly ahead of the break.
        static bool IsNextPageSectionMark(IReadOnlyList<DocumentElement> elements, int index, ParagraphElement paragraph) =>
            paragraph is {Runs.Count: 0, Properties.Borders: null or {HasAnyBorder: false}} &&
            index + 1 < elements.Count &&
            elements[index + 1] is SectionBreakElement {BreakType: not SectionBreakType.Continuous};

        // Places a next-page section break's mark paragraph, which Word lets take no room when it does not
        // fit: a page filled exactly by 54 exact 12pt lines and closed by the empty sectPr paragraph is one
        // page, the next section opening on page 2 (_probe_sbo1) — where the same empty paragraph WITHOUT
        // the sectPr, or followed by a page break, gets a blank page of its own (_probe_sbo2 / _sbo3). So
        // when the mark alone overflows onto a fresh page it is taken back off it, and the section break
        // then finds the page untouched and opens the next section there rather than a page later.
        // 28 pages across 19 corpus documents are this shape.
        void PlaceSectionMark(ParagraphElement paragraph, float keepAfter, float closingReserve, float afterAboveNotes)
        {
            var pagesBefore = bodies.Count;
            PlaceParagraph(paragraph, keepAfter, closingReserve, afterAboveNotes);
            if (bodies.Count == pagesBefore || HasVisibleContent(items))
            {
                return;
            }

            items.Clear();
            currentColumn = 0;
            y = contentTop;
            columnTop = contentTop;
            atRegionTop = true;
            lastAfter = 0;
        }

        // A page carries visible content if it has anything beyond empty spacer lines — a table row, an image,
        // a shape, or a line with real text or an inline image.
        static bool HasVisibleContent(IReadOnlyList<PlacedItem> pageItems)
        {
            foreach (var item in pageItems)
            {
                if (item is not PlacedLine line || line.Images.Count > 0 || line.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text)))
                {
                    return true;
                }
            }

            return false;
        }

        // Wraps each page body in its header background, header/footer text bands and — now the total is
        // known — its resolved page-number fields, producing the final pages: those not already handed
        // to OnPageReady or let go to count them (CountPast).
        List<LaidOutPage> AssemblePages()
        {
            var numbering = Counted() ?? PageNumbers();
            for (var index = released; index < bodies.Count; index++)
            {
                pages.Add(AssemblePage(index, numbering[index]));
            }

            return pages;
        }

        // The numbering an earlier flow counted (Numbering), where it numbers every page this one has
        // finished, as it does unless the two flows came to different pages
        PageNumbering[]? Counted()
        {
            if (Numbering is { } counted &&
                counted.Length >= bodies.Count)
            {
                return counted;
            }

            return null;
        }

        // Hands the pages finished since the last call to OnPageReady, numbered as PageNumbers numbers
        // them, and lets go of what the flow kept of each: its items and its floats. Past CountPast
        // pages, a flow that hands none on lets them go all the same. Called after each element, and in
        // a table before each row: nothing places anything on a page once the element it ended in is
        // done, and in a table nothing once the next row has started; what reaches back, a sheet's
        // drawings (PlaceSheetUnderFloatsSteps), is hung on a page before the step that lets it go.
        void ReleaseFinishedPages()
        {
            if (released == bodies.Count)
            {
                return;
            }

            if (OnPageReady is { } ready)
            {
                var counted = Counted();
                for (; released < bodies.Count; released++)
                {
                    var body = bodies[released];
                    var displayed = DisplayedNumber(released, body, releasedNumber);
                    var numbering = counted?[released] ?? new(displayed, Total: 0, SectionPages: 0, ChapterSeparator: body.Started.ChapterSeparator);
                    ready(AssemblePage(released, numbering));
                    bodies[released] = body with
                    {
                        Items = []
                    };
                    releasedNumber = body.RestartAfter ?? displayed;
                }
            }
            else if (CountPast is { } held &&
                     bodies.Count > held)
            {
                for (; released < bodies.Count; released++)
                {
                    bodies[released] = bodies[released] with
                    {
                        Items = []
                    };
                }
            }
            else
            {
                return;
            }

            var kept = 0;
            var runStart = floatRunStart;
            for (var index = 0; index < bodyFloats.Count; index++)
            {
                if (bodyFloats[index].Page < released)
                {
                    if (index < floatRunStart)
                    {
                        runStart--;
                    }

                    continue;
                }

                bodyFloats[kept] = bodyFloats[index];
                kept++;
            }

            bodyFloats.RemoveRange(kept, bodyFloats.Count - kept);
            floatRunStart = runStart;
        }

        // One page body wrapped in its bands and floats.
        LaidOutPage AssemblePage(int index, PageNumbering numbering)
        {
            var pageNumber = index + 1;
            // The page is the section's it started in (pageStarted): its size and page border, and the
            // header the body cleared and the top and bottom margins it kept. The columns a continuous
            // break switched it to go with it as its regions.
            var (body, _, started, regions, sectionFirst, filler, _) = bodies[index];

            // A parity filler is bare: Word draws no band on it.
            if (filler)
            {
                return new(pageNumber, started, body);
            }

            // The behind-text header/footer images follow the same first/even-page variant as the band
            // text, so a title page's decorative frame or illustration comes from its first-page header.
            // They stand where the bands put them: a float anchored to a band paragraph from that
            // paragraph's top, one anchored to a margin strip in the strip the header or footer leaves.
            var paragraphTops = new Dictionary<ParagraphElement, float>(ReferenceEqualityComparer.Instance);
            var headerBand = HeaderBand(pageNumber, sectionFirst, numbering, started, paragraphTops);
            var footerBand = FooterBand(pageNumber, sectionFirst, numbering, started, paragraphTops, out var footerTop);
            var headerContent = SelectVariant(started, sectionFirst, pageNumber, isHeader: true);
            var frame = new BandFrame(
                paragraphTops,
                HeaderReservedTop(started, headerContent),
                Math.Min((float) (started.HeightPoints - started.MarginBottom), footerTop),
                footerTop);
            var backgroundImages = ResolveBandImages(headerContent, numbering, started, isFooter: false, frame);
            var footerImages = ResolveBandImages(SelectVariant(started, sectionFirst, pageNumber, isHeader: false), numbering, started, isFooter: true, frame);

            // Body floats: behind-text ones paint under the body (over the header background), in-front
            // ones over it. Anchored on the page they were reached on.
            var behindFloats = bodyFloats
                .Where(_ => _.Page == index &&
                            _.Behind)
                .OrderBy(_ => _.Order)
                .Select(_ => _.Item)
                .ToList();
            var frontFloats = bodyFloats
                .Where(_ => _.Page == index &&
                            !_.Behind)
                .OrderBy(_ => _.Order)
                .Select(_ => _.Item)
                .ToList();

            // The whole header/footer story paints BELOW every body item, floats included — w:behindDoc
            // orders a float against the body TEXT and says nothing about the bands, which are under it
            // either way. Word-probed (_probe_footerz: opaque page-anchored rectangles, behindDoc="1"
            // and "0", over a three-word footer both bury their word; business-plans/13's cover footer
            // lies under its behind-text title rectangle).
            var pageItems = backgroundImages.Count == 0 &&
                            footerImages.Count == 0 &&
                            headerBand.Count == 0 &&
                            footerBand.Count == 0 &&
                            behindFloats.Count == 0 &&
                            frontFloats.Count == 0
                ? body
                : (IReadOnlyList<PlacedItem>) [.. backgroundImages, .. footerImages, .. headerBand, .. footerBand, .. behindFloats, .. body, .. frontFloats];
            return new(pageNumber, started, pageItems)
            {
                ColumnRegions = regions
            };
        }

        // Each flow paragraph's PRE-SPACING top — the previous paragraph's bottom with the space-after it
        // kept, before this paragraph's own space-before — which is Word's paragraph-anchor reference.
        // Probed both ways: an offset-0 anchored shape on a 60pt-before paragraph sits at the previous
        // paragraph's bottom edge (_probe_anchor_ref), and one under a paragraph with 48pt after sits
        // 48pt below that edge, at its own line's top, in DrawingML and VML alike, and stays there when
        // the anchor paragraph asks 24pt before as well (_probe_anchorafter, 2026-10-30). A float whose
        // anchor paragraph laid out before the float resolves from here. Keyed, as the two maps below are,
        // by the paragraph as parsed, which is the one a float names: the flow may be setting a copy of it
        // with its page fields read (MapPageFields) or its indents mirrored (MirrorForPage).
        readonly Dictionary<ParagraphElement, float> paragraphPreSpacingTops = [];

        // The column each flow paragraph's first line is set in, recorded with its pre-spacing top: a
        // column- or character-anchored float resolves its X against its anchor's column, which is not
        // the column the flow has reached once the paragraph ran on into the next one.
        readonly Dictionary<ParagraphElement, int> paragraphColumns = [];

        // Non-wrapping floats waiting for their anchor paragraph's first line to place, so a float follows
        // its paragraph when that line page-breaks away (letters/05 page 2). Word never splits a float
        // from its anchor paragraph (_probe_float_push: a 76pt shape anchored at a page's last paragraph
        // stays with it and CLIPS at the page edge rather than pushing the paragraph over).
        readonly Dictionary<ParagraphElement, List<DocumentElement>> anchorDeferredFloats = [];

        // w:mirrorIndents substitutions made this run, by the paragraph each stands in for.
        readonly Dictionary<ParagraphElement, ParagraphElement> mirrorSubstitutes = [];

        /// <summary>
        /// Word-measured mirror rule (<c>_probe_mirror</c>, <c>_probe_mirror2</c> — hanging and
        /// firstLine swept on both parities; complex_spacing's Combination 7 confirms on a real
        /// document): an even page keeps the declared indents; an odd page mirrors the box. With
        /// F = firstLine − hanging, every line's right inset becomes left + F, the continuation
        /// left becomes right − min(F, 0), and the first-line delta F itself is unchanged — in
        /// field terms left' = right + hanging, right' = left + firstLine − hanging. Parity is
        /// decided greedily from the page the paragraph starts on, like Word's own layout; a
        /// mirror paragraph that splits across the page boundary keeps its starting parity.
        /// </summary>
        ParagraphElement MirrorForPage(ParagraphElement paragraph)
        {
            var properties = paragraph.Properties;
            if (!properties.MirrorIndents ||
                bodies.Count % 2 != 0 ||
                properties is
                {
                    LeftIndentPoints: 0,
                    RightIndentPoints: 0,
                    HangingIndentPoints: 0,
                    FirstLineIndentPoints: 0
                })
            {
                return paragraph;
            }

            if (mirrorSubstitutes.TryGetValue(paragraph, out var existing))
            {
                return existing;
            }

            var mirrored = paragraph.Rebuilt(
                paragraph.Runs,
                properties with
                {
                    LeftIndentPoints = properties.RightIndentPoints + properties.HangingIndentPoints,
                    RightIndentPoints = properties.LeftIndentPoints + properties.FirstLineIndentPoints - properties.HangingIndentPoints,
                });
            mirrorSubstitutes[paragraph] = mirrored;
            return mirrored;
        }

        // Emits a body float now when its Y is absolute (page/margin) or it has no recorded anchor;
        // defers a paragraph-anchored one until its anchor paragraph's top is known. Resolving from the
        // cursor at emission ran agendas-minutes/05's decorative shapes a paragraph-gap low, and static
        // previous/next-paragraph choices invert that document against menus/05 — only the recorded
        // anchor serves both.
        void EmitBodyFloat(DocumentElement element, VerticalAnchor verticalAnchor, ParagraphElement? anchor)
        {
            if (!IsAbsoluteY(verticalAnchor) &&
                anchor != null &&
                paragraphPreSpacingTops.TryGetValue(anchor, out var placedTop))
            {
                // The anchor paragraph laid out BEFORE this float reached the flow (a background-shape
                // drawing flushes the paragraph first) — resolve against its recorded pre-spacing top and
                // the column its first line went to.
                EmitBodyFloatAt(element, placedTop, paragraphColumns[anchor]);
                return;
            }

            // A page- or margin-anchored float whose anchor paragraph has ALREADY laid out (its drawing run
            // follows the paragraph's text) belongs to the page that paragraph just landed on. Deferring it
            // to the anchor would wait for a first line that has come and gone, stranding the float until
            // the flow's end drained it onto the document's LAST page (_probe_valign's H: a page-anchored
            // box after its paragraph's text landed eight pages late). Its X still follows the column the
            // paragraph started in, which the text may since have run on from.
            if (anchor != null &&
                paragraphColumns.TryGetValue(anchor, out var anchorColumn))
            {
                EmitBodyFloatAt(element, y, anchorColumn);
                ResolvePendingFloats();
                return;
            }

            // Forward case: the anchor paragraph is still ahead. The float defers to that paragraph's
            // first-line placement, which pins both the anchor top and the page even when the paragraph
            // breaks to a new region first. What its text keeps clear of the paragraph says itself
            // (PlaceWraps), so one that wraps need not go ahead of it.
            if (anchor != null)
            {
                if (!anchorDeferredFloats.TryGetValue(anchor, out var deferred))
                {
                    deferred = [];
                    anchorDeferredFloats[anchor] = deferred;
                }

                deferred.Add(element);
                return;
            }

            EmitBodyFloatAt(element, y);
        }

        // How far a float stands from where the file has it, for a member of a group that goes by its text
        (float X, float Y) GroupShift(DocumentElement element)
        {
            if (element.Group is not { } group)
            {
                return default;
            }

            var place = TextBoxSize.Place(group, measurer);
            return (place.ShiftX, place.ShiftY);
        }

        // Places one body float, resolving a paragraph-relative Y against anchorTop (page/margin anchors
        // are absolute and ignore it) and a column- or character-relative X against column, the anchor
        // paragraph's column where it is known and the flow's current one otherwise.
        void EmitBodyFloatAt(DocumentElement element, float anchorTop, int? column = null)
        {
            var anchorColumn = column ?? currentColumn;
            var (groupX, groupY) = GroupShift(element);

            float AnchoredX(HorizontalAnchor anchor, double offset, double? percent) =>
                FloatX(anchor, offset, percent, anchorColumn) + groupX;

            float AnchoredY(VerticalAnchor anchor, double offset, double? percent) =>
                FloatY(anchor, offset, percent, anchorTop) + groupY;

            switch (element)
            {
                case FloatingImageElement image when IsDrawable(image):
                {
                    var imageX = AnchoredX(image.HorizontalAnchor, image.HorizontalPositionPoints, image.HorizontalPositionPercent);
                    var imageY = AnchoredY(image.VerticalAnchor, image.VerticalPositionPoints, image.VerticalPositionPercent);
                    foreach (var item in PlaceImageItems(image, imageX, imageY))
                    {
                        AddBodyFloat(item, image.BehindText, IsAbsoluteY(image.VerticalAnchor));
                    }

                    break;
                }

                case FloatingShapeElement shape:
                    foreach (var item in ShapeItems(shape, AnchoredX(shape.HorizontalAnchor, shape.HorizontalPositionPoints, shape.HorizontalPositionPercent), AnchoredY(shape.VerticalAnchor, shape.VerticalPositionPoints, shape.VerticalPositionPercent)))
                    {
                        AddBodyFloat(item, shape.BehindText, IsAbsoluteY(shape.VerticalAnchor));
                    }

                    break;

                case FloatingTextBoxElement declaredBox:
                {
                    var textBox = TextBoxSize.Of(declaredBox, measurer);
                    PlaceTextBox(
                        textBox,
                        AnchoredX(textBox.HorizontalAnchor, textBox.HorizontalPositionPoints, textBox.HorizontalPositionPercent),
                        AnchoredY(textBox.VerticalAnchor, textBox.VerticalPositionPoints, textBox.VerticalPositionPercent));
                    break;
                }

                case FloatingChartElement chart:
                    PlaceChart(chart, FloatX(chart.HorizontalAnchor, chart.HorizontalPositionPoints, null, anchorColumn), AnchoredY(chart.VerticalAnchor, chart.VerticalPositionPoints, null));
                    break;
            }
        }

        // A chart is drawn here rather than at parse, where its labels could not be measured: its bars,
        // rules and slices become placed shapes and its labels laid-out paragraphs (ChartComposer).
        void PlaceChart(FloatingChartElement chart, float chartX, float chartY)
        {
            foreach (var item in ChartItems(chart, chartX, chartY))
            {
                AddBodyFloat(item, false, IsAbsoluteY(chart.VerticalAnchor));
            }
        }

        IEnumerable<PlacedItem> ChartItems(FloatingChartElement chart, float chartX, float chartY) =>
            ComposeChart(chart.Chart, chartX, chartY, (float) chart.WidthPoints, (float) chart.HeightPoints, chart.Scale);

        // A chart's text is laid out as a cell's content is, in a flow of its own: its lines are not a slide's
        // (CanonicalParagraphMeasurer.ChartText), nor on the pixels a Word page's are (LineStart). A label's box
        // is no wider than its text, and rounding that and the room left in it stood chart_column_line's title
        // 0.6pt to the right of where Word draws it.
        List<PlacedItem> ComposeChart(ChartModel chart, float x, float y, float width, float height, double scale = 1)
        {
            var text = measurer.ChartText;
            var labels = chartLabels ??= new(text, new() {DrawsAtLinearAdvances = true}, current, null, null, null, null, null, null, null);
            var composer = new ChartComposer(text, (content, left, top, boxWidth, boxHeight, alignment) =>
                labels.LayoutCellContent(new()
                {
                    Content = content
                }, left, top, boxWidth, boxHeight, alignment));
            return [.. composer.Compose(chart, x, y, width, height, scale).SelectMany(WithPictures)];
        }

        // What in a chart is filled with a picture is drawn as any shape so filled is, and its outline over it
        static IEnumerable<PlacedItem> WithPictures(PlacedItem item)
        {
            switch (item)
            {
                case PlacedClipGroup clip when clip.Items.Any(_ => _ is PlacedShape {Shape.ImageData: not null}):
                    yield return clip with
                    {
                        Items = [.. clip.Items.SelectMany(WithPictures)]
                    };
                    break;
                case PlacedShape {Shape: {ImageData: { } data} shape}:
                    foreach (var part in Parts(ShapeImage(shape, item.X, item.Y, data)))
                    {
                        yield return part;
                    }

                    if (shape.LineColorHex != null)
                    {
                        yield return new PlacedShape(item.X, item.Y, item.Width, item.Height, new()
                        {
                            WidthPoints = shape.WidthPoints,
                            HeightPoints = shape.HeightPoints,
                            LineColorHex = shape.LineColorHex,
                            LineWidthPoints = shape.LineWidthPoints,
                            LineAlpha = shape.LineAlpha,
                            LineJoin = shape.LineJoin,
                            Subpaths = shape.Subpaths
                        });
                    }

                    break;
                default:
                    yield return item;
                    break;
            }
        }

        Flow? chartLabels;

        // Absolute X of a body float: a page-anchored offset is from the page's left, a margin-anchored one
        // from the content's left, and a column- or character-anchored one from the left of the column the
        // anchor paragraph's first line is set in (column; a character anchor approximated by its column), as
        // Word places them in a multi-column section. A percentage offset (wp14:pctPosHOffset) resolves as
        // that fraction of the anchor's reference width: the page, the content box or the column. With one
        // column the column is the content box. Nested-frame anchors are not modelled.
        float FloatX(HorizontalAnchor anchor, double offset, double? percent, int column)
        {
            var (baseX, width) = anchor switch
            {
                HorizontalAnchor.Page => (0f, (float) current.WidthPoints),
                HorizontalAnchor.Margin => (fullContentLeft, fullContentWidth),
                _ => (ColumnLeftAt(column), columnWidth)
            };
            if (percent is { } fraction)
            {
                return baseX + (float) (fraction * width);
            }

            return baseX + (float) offset;
        }

        // Absolute Y of a body float: page-anchored from the top edge, margin-anchored from the top margin,
        // otherwise from anchorTop, its paragraph's top. A percentage offset (wp14:pctPosVOffset) resolves as
        // that fraction of the anchor's reference height (the page for a page anchor, else the content box).
        float FloatY(VerticalAnchor anchor, double offset, double? percent, float anchorTop)
        {
            var baseY = anchor switch
            {
                VerticalAnchor.Page => 0f,
                VerticalAnchor.Margin => contentTop,
                _ => anchorTop
            };
            if (percent is { } fraction)
            {
                return baseY + (float) (fraction * (anchor == VerticalAnchor.Page ? current.HeightPoints : contentHeight));
            }

            return baseY + (float) offset;
        }

        // A page/margin anchor gives the float an absolute Y independent of the flow cursor, so it belongs to
        // the page carrying the content it is anchored to rather than the page the cursor is on when its
        // element is reached — a page-2 full-page background is declared before page-1's flow finishes.
        static bool IsAbsoluteY(VerticalAnchor anchor) => anchor is VerticalAnchor.Page or VerticalAnchor.Margin;

        // The page's text keeps clear of the floats anchored to a paragraph that starts at paragraphTop in this
        // column, its own text with it (WrapArea).
        void AddWraps(ParagraphElement paragraph, float paragraphTop)
        {
            foreach (var wrap in Wraps(paragraph))
            {
                obstacles.Add(
                    wrap,
                    FloatX(wrap.HorizontalAnchor, wrap.HorizontalPositionPoints, wrap.HorizontalPositionPercent, currentColumn),
                    FloatY(wrap.VerticalAnchor, wrap.VerticalPositionPoints, wrap.VerticalPositionPercent, paragraphTop));
            }
        }

        // What text keeps clear of round a paragraph's floats, a text box being as large as its text makes it.
        IEnumerable<WrapArea> Wraps(ParagraphElement paragraph)
        {
            foreach (var wrap in paragraph.Parsed.Wraps ?? [])
            {
                yield return wrap switch
                {
                    {TextBox: { } textBox} => wrap.Round(TextBoxSize.Of(textBox, measurer)),
                    {Group: { } group} => wrap.Round(TextBoxSize.Place(group, measurer).Box),
                    _ => wrap
                };
            }
        }

        // A spreadsheet's grid with the drawings that stand over it. The drawings are emitted ahead of the
        // grid as floats placed from its top-left corner (SheetDrawingParser), so they would all sit on the
        // sheet's first page. Excel prints a drawing with the ROWS it stands over, one that a page break
        // parts coming out in two pieces (invoice-accessibility-guide's banner, logo and thumbnail). So the
        // floats are taken back, the grid is placed, and each page gets the floats shifted to where its rows
        // put them, clipped to those rows (PlacedClipGroup). Repeated print-title rows are not part of the
        // band: the sheet carries on under them.
        //
        // A page gets its floats as soon as the grid has finished it, at the step after the break that
        // finished it, so it can be let go then (ReleaseFinishedPages) rather than at the sheet's end; the
        // page the grid ends on gets them once it is placed.
        IEnumerable<int> PlaceSheetUnderFloatsSteps(TableElement sheet, float keepAfter)
        {
            var floats = bodyFloats.GetRange(floatRunStart, bodyFloats.Count - floatRunStart);
            bodyFloats.RemoveRange(floatRunStart, floats.Count);
            var nextPage = floats[0].Page;
            var origin = y;

            // How much of the sheet the pages before the next have shown.
            var shown = 0f;
            foreach (var row in PlaceTableSteps(sheet, keepAfter))
            {
                for (; nextPage < bodies.Count; nextPage++)
                {
                    shown = HangSheetFloats(sheet, floats, nextPage, bodies[nextPage].Items, origin, shown);
                }

                yield return row;
            }

            for (; nextPage < bodies.Count; nextPage++)
            {
                shown = HangSheetFloats(sheet, floats, nextPage, bodies[nextPage].Items, origin, shown);
            }

            HangSheetFloats(sheet, floats, bodies.Count, items, origin, shown);
            floatRunStart = bodyFloats.Count;
        }

        // One page's pieces of a sheet's drawings: each float the page's rows stand under, shifted to
        // where they put it and clipped to them. Returns how much of the sheet the pages up to this one
        // have shown.
        float HangSheetFloats(TableElement sheet, List<(int Page, PlacedItem Item, bool Behind, int Order)> floats, int pageIndex, IReadOnlyList<PlacedItem> pageItems, float origin, float shown)
        {
            var top = float.MaxValue;
            var bottom = float.MinValue;
            var left = float.MaxValue;
            var right = float.MinValue;
            foreach (var item in pageItems)
            {
                if (item is PlacedTableRow {IsRepeatedHeader: false} row &&
                    ReferenceEquals(row.Table, sheet))
                {
                    top = Math.Min(top, row.Y);
                    bottom = Math.Max(bottom, row.Y + row.Height);
                    left = Math.Min(left, row.X);
                    right = Math.Max(right, row.X + row.Width);
                }
            }

            if (bottom <= top)
            {
                return shown;
            }

            var bandTop = origin + shown;
            var bandBottom = bandTop + (bottom - top);
            var shift = top - bandTop;
            foreach (var (_, item, behind, order) in floats)
            {
                // A turned picture reaches outside its own box, by half its longer side at most.
                var reach = item is PlacedImage {RotationDegrees: not 0} or PlacedRotatedGroup ? Math.Max(item.Width, item.Height) / 2 : 0;
                if (item.Y + item.Height + reach < bandTop || item.Y - reach > bandBottom)
                {
                    continue;
                }

                // Clipped to the print area's columns as well as the page's rows: to-do-list's
                // chart and progress bar run past column M, its last, and Excel cuts them there
                if (item.X + item.Width + reach < left || item.X - reach > right)
                {
                    continue;
                }

                var moved = shift == 0 ? item : ShiftItem(item, shift);
                bodyFloats.Add((pageIndex, new PlacedClipGroup(left, top, right - left, bottom - top, [moved]), behind, order));
            }

            return shown + (bottom - top);
        }

        // Records a body float. An absolutely-positioned one defers until the next visible line/row reveals its
        // page; a flow-anchored one is tagged with the current cursor page, where its y offset was measured.
        void AddBodyFloat(PlacedItem item, bool behind, bool absoluteY)
        {
            var order = floatOrder++;
            if (absoluteY)
            {
                pendingFloats.Add((item, behind, order));
            }
            else
            {
                bodyFloats.Add((bodies.Count, item, behind, order));
            }
        }

        // Assigns every deferred float to the page just committed to (the current bodies.Count) and clears the
        // queue. Called once the next visible line or row lands, and again when the flow ends so a trailing
        // float settles on the last page.
        void ResolvePendingFloats()
        {
            if (pendingFloats.Count == 0)
            {
                return;
            }

            foreach (var (item, behind, order) in pendingFloats)
            {
                bodyFloats.Add((bodies.Count, item, behind, order));
            }

            pendingFloats.Clear();
        }

        // A floating text box (TextBoxItems), each part tagged with the page the flow has reached, like the
        // other body floats, and painted behind or in front of the text per BehindText.
        void PlaceTextBox(FloatingTextBoxElement textBox, float boxX, float boxY)
        {
            foreach (var item in TextBoxItems(textBox, boxX, boxY))
            {
                AddBodyFloat(item, textBox.BehindText, IsAbsoluteY(textBox.VerticalAnchor));
            }
        }

        // A text box whose text runs in columns (a:bodyPr/@numCol): laid out at one column's width, then
        // poured from the top of each column to the text rect's foot and on into the next, the last
        // column taking whatever is left. fashion-infographics-poster's footer sets its disclaimer in two.
        List<PlacedItem> LayoutTextBoxColumns(FloatingTextBoxElement textBox, float textX, float textY, float textWidth, float textHeight)
        {
            var count = textBox.Columns;
            var spacing = (float) textBox.ColumnSpacingPoints;
            var columnWidth = Math.Max(0, (textWidth - spacing * (count - 1)) / count);
            var content = LayoutCellContent(
                new()
                {
                    Content = textBox.Content
                },
                textX,
                textY,
                columnWidth,
                textHeight,
                CellVerticalAlignment.Top);

            var poured = new List<PlacedItem>(content.Count);
            var column = 0;
            var lift = 0f;
            foreach (var item in content)
            {
                var top = item.Y - lift;
                if (column < count - 1 &&
                    top > textY &&
                    top + item.Height > textY + textHeight)
                {
                    column++;
                    lift = item.Y - textY;
                }

                poured.Add(ShiftItem(item, column * (columnWidth + spacing), -lift));
            }

            return poured;
        }

        // A text box's text where it is drawn: turned with its box about the box's middle (labels/06's "ADMIT
        // ONE" stubs), and a quarter more where it runs up or down the box. That is laid out in a box as wide as
        // this one is tall, about the same middle, whose sides turn onto this one's.
        IReadOnlyList<PlacedItem> TextBoxText(FloatingTextBoxElement textBox, float boxX, float boxY)
        {
            var boxWidth = (float) textBox.WidthPoints;
            var boxHeight = (float) textBox.HeightPoints;
            var insets = textBox.Insets;
            var turned = textBox.TextRotationDegrees;
            if (textBox.Direction == TextBoxDirection.Horizontal)
            {
                var content = LayoutTextBoxContent(textBox, insets, boxX, boxY, boxWidth, boxHeight);
                return turned == 0 ? content : [new PlacedRotatedGroup(boxX, boxY, boxWidth, boxHeight, content, turned)];
            }

            var up = textBox.Direction == TextBoxDirection.BottomToTop;
            insets = up
                ? new(insets.Bottom, insets.Left, insets.Top, insets.Right)
                : new(insets.Top, insets.Right, insets.Bottom, insets.Left);
            var left = boxX + (boxWidth - boxHeight) / 2;
            var top = boxY + (boxHeight - boxWidth) / 2;
            var text = LayoutTextBoxContent(textBox, insets, left, top, boxHeight, boxWidth);
            return [new PlacedRotatedGroup(left, top, boxHeight, boxWidth, text, turned + (up ? -90 : 90))];
        }

        // A text box's content, laid out in its text rect, the box less its insets, and cut to it.
        IReadOnlyList<PlacedItem> LayoutTextBoxContent(FloatingTextBoxElement textBox, WordArtInsets insets, float boxX, float boxY, float boxWidth, float boxHeight)
        {
            var textX = boxX + (float) insets.Left;
            var textY = boxY + (float) insets.Top;
            var textWidth = Math.Max(0, boxWidth - (float) (insets.Left + insets.Right));
            var textHeight = Math.Max(0, boxHeight - (float) (insets.Top + insets.Bottom));
            if (textBox.Columns > 1)
            {
                return CutPictures(LayoutTextBoxColumns(textBox, textX, textY, textWidth, textHeight), textX, textY, textX + textWidth, textY + textHeight);
            }

            var content = LayoutCellContent(
                new()
                {
                    Content = textBox.Content,
                    Properties = new()
                    {
                        ClipOverflow = textBox.AnchorsOverflow
                    }
                },
                textX,
                textY,
                textWidth,
                textHeight,
                textBox.VerticalAlignment);

            if (textBox.Direction == TextBoxDirection.TopToBottomRightward)
            {
                // The same lines from the other side.
                var sides = textY + textY + textHeight;
                content = [.. content.Select(_ => ShiftItem(_, 0, sides - _.Y - _.Height - _.Y))];
            }

            content = CutPictures(content, textX, textY, textX + textWidth, textY + textHeight);
            if (!textBox.HidesOverflow)
            {
                return content;
            }

            var start = (float) textBox.SideRoom.Start;
            return CutTo(textX - start, textY, textWidth + start + (float) textBox.SideRoom.End, textHeight, content);
        }

        // What Word shows of the text in a box of fixed size: what is inside the text rect, a line that crosses
        // its top or its foot cut through, and past its sides as much as the body's side insets. Word-probed
        // (Word 16's XPS, 2026-12-24): six lines in a 36pt box under a 0.75pt line, anchored anywhere, are drawn
        // under a clip from 187.3 to 216.2 where the box is 183.5 to 219.5; with 20pt and 12pt insets that is
        // 203.6 to 231.8 of a 60pt box; an ellipse's is in its own text rect; insets that leave no room draw
        // nothing. A box whose text all fits is left as it is.
        static IReadOnlyList<PlacedItem> CutTo(float left, float top, float width, float height, IReadOnlyList<PlacedItem> content)
        {
            if (height <= 0)
            {
                return [];
            }

            // A line drawn to the last hundredth of a point of the room it was given fits it
            const float slack = 0.05f;
            var shown = new List<PlacedItem>(content.Count);
            var cut = false;
            foreach (var item in content)
            {
                var reach = Reach(item);
                if (reach.Top < top + height && reach.Bottom > top - slack)
                {
                    shown.Add(item);
                    cut |= reach.Left < left - slack ||
                           reach.Top < top - slack ||
                           reach.Right > left + width + slack ||
                           reach.Bottom > top + height + slack;
                }
            }

            return cut ? [new PlacedClipGroup(left, top, width, height, shown)] : shown;
        }

        // How far an item draws: its box, and for a line what stands in it. Its text may be larger than an exact
        // line is tall, and stands on a baseline four fifths of the way down one.
        static (float Left, float Top, float Right, float Bottom) Reach(PlacedItem item)
        {
            var reach = (Left: item.X, item.Y, Right: item.X + item.Width, Bottom: item.Y + item.Height);
            if (item is not PlacedLine line)
            {
                return reach;
            }

            foreach (var run in line.Runs)
            {
                var size = (float) run.Properties.FontSizePoints;
                var baseline = line.Baseline - run.BaselineShift;
                reach = (
                    Math.Min(reach.Left, run.X),
                    Math.Min(reach.Y, baseline - size * 0.8f),
                    Math.Max(reach.Right, run.X + run.Width),
                    Math.Max(reach.Bottom, baseline + size * 0.2f));
            }

            foreach (var image in line.Images)
            {
                reach = (
                    Math.Min(reach.Left, image.X),
                    Math.Min(reach.Y, image.Y),
                    Math.Max(reach.Right, image.X + image.Width),
                    Math.Max(reach.Bottom, image.Y + image.Height));
            }

            return reach;
        }

        // A text frame (w:framePr), which FrameGrouper took out of the flow. It takes no room of its own:
        // the text after it goes on where it stood, round it.
        //
        // One anchored to the text goes to the next column or page when it is taller than what is left of
        // this one, and the text after it goes with it. Word-probed 2026-12-25 on a page filled line by line:
        // its own height counts, and how far under its anchor it stands does not, so one with an offset stays
        // though it reaches past the margin. One anchored to the margin or the page stays on the page it is
        // reached on, though that page is full and the text after it goes to the next.
        void PlaceFrame(PositionedFrameElement element, ParagraphElement? next)
        {
            var frame = element.Frame;
            opensWithFrame |= frame.Wrap != FrameWrap.NotBeside && bodies.Count == 0 && items.Count == 0 && currentColumn == 0;

            // The space the paragraph before keeps against the one after stands above the frame.
            var gap = 0f;
            if (!atRegionTop)
            {
                gap = next == null
                    ? lastAfter
                    : ParagraphGap.Between(lastAfter, lastContextual, lastStyleId, lastIsParagraph, next.Properties).After;
            }

            var (width, height) = FrameSize(element, columnWidth);
            if (frame.VerticalAnchor == VerticalAnchor.Paragraph &&
                !atRegionTop &&
                y + gap + height > contentBottom)
            {
                AdvanceColumnOrPage();
                gap = 0;
                (width, height) = FrameSize(element, columnWidth);
            }

            var area = new FrameArea(current, ColumnLeft, columnWidth, contentTop, pageContentBottom, bodies.Count % 2 == 0);
            var left = area.Left(frame, width);
            var top = area.Top(frame, height, y + gap);
            var tops = new List<float>();
            foreach (var item in FrameItems(element, left, top, width, height, tops))
            {
                AddBodyFloat(item, behind: false, absoluteY: false);
            }

            AddFrame(obstacles, element, left, top, width, height);

            var paragraphs = element.Content.OfType<ParagraphElement>().ToList();
            for (var index = 0; index < paragraphs.Count; index++)
            {
                var paragraph = paragraphs[index].Parsed;
                paragraphPreSpacingTops[paragraph] = tops[index];
                paragraphColumns[paragraph] = currentColumn;
                if (anchorDeferredFloats.Remove(paragraph, out var deferredFloats))
                {
                    foreach (var deferred in deferredFloats)
                    {
                        EmitBodyFloatAt(deferred, tops[index]);
                    }
                }
            }

            CommitNotes(element.Content, y);
        }

        // Whether a text frame came before any of the document's text. Word then drops the first paragraph's
        // space before, which it otherwise keeps on the document's first page (probed 2026-12-25 with 40pt
        // before, the frame anchored to the text, the margin and the page), but under a frame with nothing
        // beside it.
        bool opensWithFrame;

        // The paragraph that comes next in the flow, or null where something else does.
        static ParagraphElement? NextFlowParagraph(IReadOnlyList<DocumentElement> elements, int index)
        {
            for (var next = index + 1; next < elements.Count; next++)
            {
                if (TakesFlowSpace(elements[next]))
                {
                    return FlowParagraph(elements[next]);
                }
            }

            return null;
        }

        // How large a frame is. Without a width it is as wide as its text when that is one line of one
        // paragraph, indents included, and as wide as the column it stands in otherwise. A height is the
        // least it has or, exact, all it has; without one it is as tall as its content, the space before
        // its first paragraph and after its last one in it.
        (float Width, float Height) FrameSize(PositionedFrameElement element, float columnWidth)
        {
            var frame = element.Frame;
            var width = frame.WidthPoints is { } given
                ? (float) given
                : FrameTextWidth(element, columnWidth) ?? columnWidth;
            var height = LayoutCellFragment(FrameCell(element), 0, 0, width, 0, CellVerticalAlignment.Top, default, budget: null).Height;
            if (frame.HeightPoints is { } declared)
            {
                height = frame.HeightRule switch
                {
                    FrameHeightRule.Exact => (float) declared,
                    FrameHeightRule.AtLeast => Math.Max(height, (float) declared),
                    _ => height
                };
            }

            return (width, height);
        }

        float? FrameTextWidth(PositionedFrameElement element, float columnWidth)
        {
            if (element.Content is not [ParagraphElement paragraph] ||
                measurer.LayoutLineContents(paragraph, columnWidth).Count > 1)
            {
                return null;
            }

            // The width is that of the text's advances, and the lines are broken by the same.
            return Math.Min(columnWidth, measurer.MeasureUnwrappedWidth(paragraph));
        }

        static TableCell FrameCell(PositionedFrameElement element) =>
            new()
            {
                Content = element.Content
            };

        // A frame's content where the frame stands. The shading and the border of its last paragraph reach
        // down to the foot of a frame taller than its text, and stop at the foot of one that is shorter, whose
        // text goes on past it (Word-probed 2026-12-25, a frame of exactly 60pt and of at least 60pt round two
        // lines, and of exactly 15pt round three).
        List<PlacedItem> FrameItems(PositionedFrameElement element, float left, float top, float width, float height, List<float>? tops = null)
        {
            var (content, _, contentHeight) = LayoutCellFragment(FrameCell(element), left, top, width, 0, CellVerticalAlignment.Top, default, budget: null, paragraphTops: tops);
            List<PlacedItem> result = [.. content];
            if (Math.Abs(height - contentHeight) < 0.01f ||
                element.Content[^1] is not ParagraphElement {Properties: var last})
            {
                return result;
            }

            var foot = top + height;
            var borderFoot = foot;
            if (last.Borders is {HasAnyBorder: true} borders &&
                BorderStroke.Draws(borders.Bottom))
            {
                borderFoot -= (float) BorderStroke.ParagraphEdgeReserve(borders.Bottom);
            }

            var stretches = height > contentHeight &&
                            (last.Borders is {HasAnyBorder: true} || !string.IsNullOrEmpty(last.BackgroundColorHex));
            var shading = stretches ? result.FindLastIndex(_ => _ is PlacedShading) : -1;
            var border = stretches ? result.FindLastIndex(_ => _ is PlacedBorder {Height: > 0}) : -1;
            for (var index = result.Count - 1; index >= 0; index--)
            {
                switch (result[index])
                {
                    case PlacedShading box when index == shading || box.Y + box.Height > borderFoot:
                        result[index] = box with
                        {
                            Height = Math.Max(0, borderFoot - box.Y)
                        };
                        break;
                    case PlacedBorder box when index == border || box.Y + box.Height > borderFoot:
                        result[index] = box with
                        {
                            Height = Math.Max(0, borderFoot - box.Y)
                        };
                        break;
                }
            }

            return result;
        }

        // The room a frame takes from the text beside it: its box, its paragraphs' borders, which hang
        // outside its width, and its own distances. Word sets text beside a frame in a stretch wider than
        // 18pt, and in compatibility mode 14 and older only in one wider than 72pt (probed 2026-12-25 by the
        // twip: 360 twips no and 361 yes, either side of the frame; 1440 no and 1450 yes).
        void AddFrame(WrapObstacles around, PositionedFrameElement element, float left, float top, float width, float height)
        {
            var frame = element.Frame;
            var above = (float) frame.VerticalSpacePoints;
            switch (frame.Wrap)
            {
                case FrameWrap.None:
                    return;
                case FrameWrap.NotBeside:
                    around.AddAcross(top - above, top + height + above);
                    return;
            }

            var beside = (float) frame.HorizontalSpacePoints;
            var before = 0f;
            var after = 0f;
            foreach (var content in element.Content)
            {
                if (content is ParagraphElement {Properties: {Borders: {HasAnyBorder: true} borders} properties})
                {
                    before = Math.Max(before, EdgeReserve(borders.Left, properties.BorderLeftSpacePoints));
                    after = Math.Max(after, EdgeReserve(borders.Right, properties.BorderRightSpacePoints));
                }
            }

            around.AddBeside(left - before - beside, top - above, left + width + after + beside, top + height + above, WrapTextSide.BothSides, compatibility.LeastBesideFrame);
        }

        // A floating table (w:tblpPr): positioned by its own offsets from a page/margin/text anchor, laid out
        // reusing the nested-table layout with no page breaks. A text-anchored table flows with the
        // surrounding text — it renders at the cursor (nudged by tblpY) and leaves the cursor at its bottom,
        // so the following content clears it (Word wraps a full-width one below rather than beside it,
        // agendas-minutes/11's Date/Time block). A page/margin-anchored table sits absolutely on top of the
        // layout and takes no flow space, deferred to its content's page like the other absolute floats.
        void PlaceFloatingTable(TableElement table)
        {
            var columnCount = TableLayout.GetColumnCount(table);
            var tableWidth = TableLayout.CalculateColumnWidths(table, columnCount, fullContentWidth, measurer).Sum();
            var (areaLeft, areaWidth) = table.Properties.FloatingHorizontalAnchor switch
            {
                FloatingTableHorizontalAnchor.Page => (0f, (float) current.WidthPoints),
                FloatingTableHorizontalAnchor.Margin => (fullContentLeft, fullContentWidth),
                _ => (ColumnLeft, columnWidth)
            };
            var oddPage = bodies.Count % 2 == 0;
            var alignment = table.Properties.FloatingAlignment switch
            {
                FloatingTableAlignment.Center => TextAlignment.Center,
                FloatingTableAlignment.Right => TextAlignment.Right,
                FloatingTableAlignment.Inside when !oddPage => TextAlignment.Right,
                FloatingTableAlignment.Outside when oddPage => TextAlignment.Right,
                _ => TextAlignment.Left
            };
            var shifts = table.Properties.Shifts;
            var offsetX = table.Properties.FloatingAlignment == null ? (float) table.Properties.FloatingXOffsetPoints : 0;
            var left = alignment switch
            {
                TextAlignment.Center => areaLeft + (areaWidth - tableWidth) / 2,
                TextAlignment.Right => areaLeft + areaWidth - tableWidth + (float) shifts.RightAligned,
                _ => areaLeft + offsetX + (float) shifts.Floating
            };

            // The rules stand from the table's offset, wherever that is, or from what its side places: the outer
            // edge of the first of them from compatibility mode 15, the first cell's text before
            // (_probe_cells4 to 6, 2026-12-24).
            var origin = alignment == TextAlignment.Left
                ? areaLeft + offsetX
                : AlignedOrigin(table, left, left + (float) shifts.RightAligned);
            var offsetY = (float) table.Properties.FloatingYOffsetPoints;

            if (table.Properties.FloatingVerticalAnchor == FloatingTableVerticalAnchor.Text)
            {
                // The previous paragraph's after-spacing precedes the table (a table has no before-spacing to
                // collapse it with), exactly as for an inline table, and never applies at a region top —
                // without this the block starts one after-gap too high (agendas-minutes/11's 30pt placeholder).
                // A contextual paragraph drops it against the table's first paragraph (ParagraphGap.BeforeTable).
                if (!atRegionTop)
                {
                    y += ParagraphGap.BeforeTable(lastAfter, lastContextual, lastStyleId, lastIsParagraph, table);
                }

                lastAfter = 0;
                lastContextual = false;
                lastStyleId = null;
                lastIsParagraph = false;

                var flowTop = y + offsetY;
                var (rows, height) = LayoutNestedTable(table, left, flowTop, tableWidth, origin);
                items.AddRange(rows);
                ResolvePendingFloats();
                y = Math.Max(y, flowTop + height);
                atRegionTop = false;
                return;
            }

            var top = table.Properties.FloatingVerticalAnchor == FloatingTableVerticalAnchor.Margin ? contentTop + offsetY : offsetY;
            var (absoluteRows, _) = LayoutNestedTable(table, left, top, tableWidth, origin);
            foreach (var item in absoluteRows)
            {
                AddBodyFloat(item, false, absoluteY: true);
            }
        }

        // Unwarped WordArt is Word's inline text box: a single line of the WordArt text, shrunk to fit and
        // set in its box by its first paragraph's w:jc (reusing the cell-content layout with a synthetic
        // paragraph), between its left and right insets. Word-probed (_probe_wordart_jc: a 400pt box at
        // 0 and 36pt insets): unset and left start at the inset, center centres, right ends at the inset.
        // The line stands for the paragraph the text was read from where that holds a page field, so the
        // page it lands on is found (BodyPageFieldTexts).
        IReadOnlyList<PlacedItem> LayoutWordArtText(string text, ParagraphElement? fields, string fontFamily, double fontSizePoints, bool bold, bool italic, string? fillColorHex, TextAlignment alignment, WordArtInsets insets, float boxX, float boxY, float boxWidth, float boxHeight)
        {
            boxX += (float) insets.Left;
            boxWidth = Math.Max(0, boxWidth - (float) (insets.Left + insets.Right));
            var properties = new RunProperties
            {
                FontFamily = fontFamily,
                FontSizePoints = fontSizePoints,
                Bold = bold,
                Italic = italic,
                ColorHex = fillColorHex
            };
            var textWidth = measurer.MeasureRunWidth(text, properties);
            var widthScale = textWidth > 0 ? boxWidth / textWidth : 1f;
            var heightScale = fontSizePoints > 0 ? boxHeight / (float) (fontSizePoints * 1.2) : 1f;
            var scale = Math.Min(Math.Min(widthScale, heightScale), 1f);
            var paragraph = new ParagraphElement
            {
                Runs =
                [
                    new()
                    {
                        Text = text,
                        Properties = properties with
                        {
                            FontSizePoints = fontSizePoints * scale
                        }
                    }
                ],
                Properties = new()
                {
                    Alignment = alignment
                },
                RebuiltFrom = fields?.Parsed
            };
            return LayoutCellContent(new()
            {
                Content = [paragraph]
            }, boxX, boxY, boxWidth, boxHeight, CellVerticalAlignment.Center);
        }

        // A block-level WordArt takes flow space (its declared height) at the current cursor, aligned by its w:jc.
        // The gap above is the paragraph gap — the larger of the preceding after-spacing and the WordArt
        // paragraph's own before — and its own after then follows the box like any paragraph's. Without
        // the preceding after the box rode up by it (wordart-envelope's warps each sat 10pt, the subtitle's
        // w:after, above Word); without its own after every later block did (wordart's arch-up paragraph
        // declares 10pt after). Never at a region top, where the break swallows the gap.
        void PlaceWordArt(WordArtElement wordArt)
        {
            if (!atRegionTop)
            {
                y += Math.Max(lastAfter, (float) wordArt.SpacingBeforePoints);
            }

            var (lineHeight, boxTop) = WordArtLine(wordArt);
            EnsureSpaceFor(lineHeight);

            // Its own after-spacing is noted once the box has its page: a box carried to a fresh page
            // starts that page's spacing over, and noted ahead of the move its after went with the old
            // page (wordart's wave, first on its page, sat flush against the chevron under it).
            lastAfter = (float) wordArt.SpacingAfterPoints;
            lastIsParagraph = false;
            var boxWidth = (float) wordArt.WidthPoints;
            items.AddRange(WordArtItems(wordArt, ColumnLeft + AlignmentOffset(wordArt.Alignment, columnWidth, boxWidth), y + boxTop, boxWidth));
            y += lineHeight;
            atRegionTop = false;
        }

        // The line an inline WordArt stands on, and how far down it the box does. Alone in its paragraph the
        // box takes that paragraph's line, as a picture alone on its line does
        // (CanonicalParagraphMeasurer.BoxLine), with its effect extent reserved around it.
        (float Height, float BoxTop) WordArtLine(WordArtElement wordArt)
        {
            var height = (float) wordArt.HeightPoints;
            if (wordArt.HostParagraph is not { } host)
            {
                return (height, 0);
            }

            var effectTop = (float) (wordArt.EffectExtent?.Top ?? 0);
            var reserved = height + effectTop + (float) (wordArt.EffectExtent?.Bottom ?? 0);
            var (lineHeight, markRoom) = measurer.BoxLine(
                new()
                {
                    Runs = [],
                    Properties = host
                },
                reserved);
            return (lineHeight, markRoom + effectTop);
        }

        // The paragraph an inline WordArt stands in, for the space it keeps from its neighbours in a header
        // or footer.
        static ParagraphProperties WordArtParagraph(WordArtElement wordArt) =>
            wordArt.HostParagraph ??
            new()
            {
                SpacingBeforePoints = wordArt.SpacingBeforePoints,
                SpacingAfterPoints = wordArt.SpacingAfterPoints
            };

        // What an inline WordArt places: a warp as one figure for the painter to draw, any other as centred text.
        IReadOnlyList<PlacedItem> WordArtItems(WordArtElement wordArt, float boxX, float boxY, float boxWidth)
        {
            var height = (float) wordArt.HeightPoints;
            if (wordArt.Transform != WordArtTransform.None)
            {
                return [new PlacedWordArt(boxX, boxY, boxWidth, height, wordArt)];
            }

            return LayoutWordArtText(wordArt.Text, wordArt.FieldParagraph, wordArt.FontFamily, wordArt.FontSizePoints, wordArt.Bold, wordArt.Italic, wordArt.FillColorHex, wordArt.TextAlignment, wordArt.Insets, boxX, boxY, boxWidth, height);
        }

        // Floating WordArt: absolutely positioned at its anchor, taking no flow space. A warp stays one
        // figure for the painter to rasterize; an unwarped one is centred text with no box chrome.
        void PlaceFloatingWordArt(FloatingWordArtElement wordArt)
        {
            var boxX = FloatX(wordArt.HorizontalAnchor, wordArt.HorizontalPositionPoints, wordArt.HorizontalPositionPercent, currentColumn);
            var boxY = FloatY(wordArt.VerticalAnchor, wordArt.VerticalPositionPoints, wordArt.VerticalPositionPercent, y);
            var absoluteY = IsAbsoluteY(wordArt.VerticalAnchor);
            foreach (var item in FloatingWordArtItems(wordArt, boxX, boxY))
            {
                AddBodyFloat(item, wordArt.BehindText, absoluteY);
            }
        }

        // What a floating WordArt places in its box at (boxX, boxY), in the body or in a band: a warp as one
        // figure, an unwarped one as centred text. A rotated one (a legacy VML WordArt's rotation, Word's
        // 315° watermark) turns about the box centre, as a rotated text box does.
        IReadOnlyList<PlacedItem> FloatingWordArtItems(FloatingWordArtElement wordArt, float boxX, float boxY)
        {
            var width = (float) wordArt.WidthPoints;
            var height = (float) wordArt.HeightPoints;
            var items = wordArt.Transform != WordArtTransform.None
                ? [new PlacedWordArt(boxX, boxY, width, height, wordArt)]
                : LayoutWordArtText(wordArt.Text, wordArt.FieldParagraph, wordArt.FontFamily, wordArt.FontSizePoints, wordArt.Bold, wordArt.Italic, wordArt.FillColorHex, wordArt.TextAlignment, wordArt.Insets, boxX, boxY, width, height);
            if (wordArt.RotationDegrees == 0 ||
                items.Count == 0)
            {
                return items;
            }

            return [new PlacedRotatedGroup(boxX, boxY, width, height, items, wordArt.RotationDegrees)];
        }

        // What a painter can draw of a floating picture. A raster picture is its bytes. An SVG picture is
        // two things: the drawing the reader made of it — null when the document uses something the
        // reader does not draw — and the raster Office saved beside it, which is what is painted then
        // (and which a file holding only the SVG does not have).
        static (byte[]? Data, SvgDrawing? Vector) Drawable(FloatingImageElement image)
        {
            if (image.ContentType != SvgDrawing.ContentType)
            {
                return (image.ImageData, null);
            }

            return (image.RasterFallbackData, SvgDrawing.For(image.ImageData, image.ContentType));
        }

        static bool IsDrawable(FloatingImageElement image) =>
            Drawable(image) is {Data.Length: > 0} or {Vector: not null};

        // What a floating picture draws as at a point: the picture itself, or — for a metafile, which no
        // painter decodes — the shapes and text its drawing composes into in the picture's box.
        IReadOnlyList<PlacedItem> PlaceImageItems(FloatingImageElement image, float x, float y, double ground = 0) =>
            PlacePicture(Playing(PlaceImage(image, x, y), image.Metafile ?? MetafileDrawing.For(image.ImageData, image.ContentType)), image.Shadow, ground);

        // A picture over its shadow
        static IReadOnlyList<PlacedItem> PlacePicture(PlacedImage picture, DrawingShadow? shadow, double ground = 0) =>
            shadow == null
                ? Fragmenter.PlacePicture(picture)
                : [ShadowPicture(picture, shadow, ground), .. Fragmenter.PlacePicture(picture)];

        // What a picture's or a shape's shadow is drawn from: itself, for SoftPictures to paint in its colour
        static PlacedImage ShadowPicture(PlacedImage drawing, DrawingShadow shadow, double ground)
        {
            var (rotation, flipHorizontal, flipVertical) = drawing.Shape is { } shape
                ? (shape.RotationDegrees, shape.FlipHorizontal, shape.FlipVertical)
                : (drawing.RotationDegrees, drawing.FlipHorizontal, drawing.FlipVertical);
            var (left, top, width, height) = shadow.Box(drawing.Width, drawing.Height, rotation, flipHorizontal, flipVertical, ground);
            return drawing with
            {
                X = drawing.X + (float) left,
                Y = drawing.Y + (float) top,
                Width = (float) width,
                Height = (float) height,
                Softening = new(drawing.Softening?.EdgePoints ?? 0, shadow.BlurPoints)
                {
                    Shadow = (shadow.ColorHex, shadow.Alpha)
                }
            };
        }

        // What each metafile draws at a size, a crop and a recolour, and the recolour that leaves for its pixels.
        // One in a header or in a table's rows is composed once for them all, its text laid out once, and
        // SoftPictures, which knows a picture by this list, draws it into pixels once.
        readonly Dictionary<(MetafileDrawing Drawing, ImageRecolor? Recolor, double X, double Y, double Width, double Height), (IReadOnlyList<PlacedItem> Items, ImageRecolor? Recolor)> playedMetafiles = [];

        // A picture with what it draws where it is a metafile's, stretched over the box that puts the part a crop
        // leaves on the picture's. A recolour that makes no colour clear is done here, to the colours it draws in.
        PlacedImage Playing(PlacedImage picture, MetafileDrawing? metafile)
        {
            if (metafile == null)
            {
                return picture;
            }

            var (x, y, width, height) = picture.Crop?.Expand(0, 0, picture.Width, picture.Height) ?? (0, 0, picture.Width, picture.Height);
            var key = (metafile, picture.Recolor, x, y, width, height);
            if (!playedMetafiles.TryGetValue(key, out var played))
            {
                var recolored = picture.Recolor is { } recolor ? metafile.Recolored(recolor) : null;
                var items = MetafileComposer.Compose(recolored ?? metafile, (float) x, (float) y, (float) width, (float) height, LayoutText);
                playedMetafiles[key] = played = (items, recolored == null ? picture.Recolor : null);
            }

            return picture with
            {
                Data = null,
                Vector = null,
                Recolor = played.Recolor,
                Metafile = played.Items
            };
        }

        // A shape, or a text box's fill and frame. One with soft edges or a blur is placed whole, since they are
        // its fill's and its line's together. Its shadow is under it, and what the shape is on may be turned.
        IEnumerable<PlacedItem> ShapeItems(FloatingShapeElement shape, float x, float y, double ground = 0)
        {
            // A metafile that repeats is not drawn
            var played = shape.ImageTile == null &&
                         MetafileDrawing.For(shape.ImageData, shape.ImageContentType) is { } metafile
                ? Playing(ShapeImage(shape, x, y, null), metafile)
                : null;
            var whole = new PlacedImage(x, y, (float) shape.WidthPoints, (float) shape.HeightPoints, null, Recolor: played?.Recolor, Softening: shape.Softening, Shape: shape, Metafile: played?.Metafile);
            var items = shape.Softening == null ? SharpItems(shape, x, y, played) : [whole];
            if (shape.Shadow is not { } shadow)
            {
                return items;
            }

            var cast = ShadowPicture(whole, shadow, ground);
            return shadow.BlurPoints == 0 &&
                   shape.InOneColor(shadow.ColorHex, shadow.Alpha, cast.Width, cast.Height) is { } plain
                ? PlaceShape(plain, cast.X, cast.Y).Concat(items)
                : items.Prepend(cast);
        }

        // What fills a slide's table or one of its cells (TableCellProperties.Fill), over the box that has come to.
        // A picture's tiles are laid from the table's corner, for a cell as well: each is where its alignment has it
        // in a box of the cell's size, but from there (PowerPoint 16, tiles aligned to the corner, the centre and
        // the far corner of cells of three sizes, 2026-12-24).
        IEnumerable<PlacedItem> TableFill(FloatingShapeElement fill, float x, float y, float width, float height, float tableX, float tableY) =>
            ShapeItems(fill.Over(width, height, x - tableX, y - tableY), x, y);

        // Text laid out in a box, as a chart's labels and a metafile's text are.
        IReadOnlyList<PlacedItem> LayoutText(IReadOnlyList<DocumentElement> content, float x, float y, float width, float height, CellVerticalAlignment alignment) =>
            LayoutCellContent(new()
            {
                Content = content
            }, x, y, width, height, alignment);

        // A floating picture placed at a point, with everything the painter turns, crops, cuts and
        // recolours it by.
        static PlacedImage PlaceImage(FloatingImageElement image, float x, float y)
        {
            var (data, vector) = Drawable(image);
            return new(x, y, (float) image.WidthPoints, (float) image.HeightPoints, data, image.RotationDegrees, image.FlipHorizontal, image.FlipVertical, image.ClipToEllipse, image.ClipSubpaths, image.Crop, Recolor: image.Recolor, Opacity: image.Opacity, Outline: image.Outline, Vector: vector, Softening: image.Softening)
            {
                ClipLayers = image.ClipLayers
            };
        }

        // Word's paragraph-border box overhangs the nominal (text extent − w:space) on the SIDES only, by a
        // constant that is not the stroke width: XPS-read on _probe_pbdrwidth / _probe_pbdrside, the left
        // rule's inner face sits 1.0pt outside and the right's 1.5pt, at every width from 1pt to 12pt, at
        // w:space 8 and 20, under indents and another page margin (0.90–0.98 and 1.50–1.55). Top and bottom
        // are nominal within 0.2pt, so this is a paint-side offset with no flow reserve.
        const float borderBoxLeftOutset = 1.0f;
        const float borderBoxRightOutset = 1.5f;

        // The flow space a border edge occupies: the width it DRAWS (BorderStroke.Extent, which floors a
        // multi-line style too thin to resolve), not what w:sz declares, plus the w:space gap between the
        // line and the rule. Zero for an edge that is not drawn.
        static float EdgeReserve(BorderEdge edge, double spacePoints)
        {
            if (BorderStroke.Draws(edge))
            {
                return (float) (BorderStroke.ParagraphEdgeReserve(edge) + spacePoints);
            }

            // A none edge draws nothing but keeps its space (BorderEdge.HoldsSpace).
            if (edge.HoldsSpace)
            {
                return (float) spacePoints;
            }

            return 0f;
        }

        // Strokes the open border run's box and closes the run. Idempotent — a closed run flushes to nothing,
        // so the region-boundary and element-boundary callers can both fire without coordinating.
        //
        // Called BEFORE the content that ends the run is placed, so the box lands in items ahead of whatever
        // follows it and paints under it, while still painting over its own members' shading.
        void FlushBorderRun()
        {
            if (borderRunProperties is not {Borders: { } borders} run)
            {
                borderRunProperties = null;
                borderRunBetweens.Clear();
                return;
            }

            // Expanded by each edge's space — the gap Word leaves between the text and the line. The bottom
            // space and rule are fitted with the run's closing line (PlaceParagraph's closingReserve), so the
            // box does not overhang the region bottom by them.
            //
            // The left edge clears the HANGING INDENT, so a list's marker sits inside the box. Word-probed
            // (the H-probe in docs/word-features.md): against a plain indent at x=146px the box moved to 116
            // for a 284tw hanging and to 93 for a 511tw one, marker or no marker; a first-line indent never
            // shifts it, and the right edge held at 1123px, so the width takes the hanging back.
            var left = ColumnLeft + (float) (run.LeftIndentPoints - run.HangingIndentPoints) - (float) run.BorderLeftSpacePoints - borderBoxLeftOutset;
            var width = borderRunWidth + (float) run.HangingIndentPoints + (float) run.BorderLeftSpacePoints + (float) run.BorderRightSpacePoints + borderBoxLeftOutset + borderBoxRightOutset;
            var top = borderRunTop - (float) run.BorderTopSpacePoints;
            var height = borderRunBottom - borderRunTop + (float) run.BorderTopSpacePoints + (float) run.BorderBottomSpacePoints;

            // Shading fills the whole border box — out to the rules, across the w:space gap —
            // not only the text lines: Word's html_css_margin_padding #CCE5FF box is solid from
            // rule to rule, 23.4px of filled padding around a 26px line at 150 DPI. Inserted at
            // the run's start so it paints BEHIND the member lines (and their own per-line bands,
            // which sit inside it), while the border itself still paints over everything.
            if (!string.IsNullOrEmpty(run.BackgroundColorHex))
            {
                items.Insert(borderRunItemsIndex, new PlacedShading(left, top, width, height, run.BackgroundColorHex));
            }

            // A box no bottom rule closes runs its sides on through the closing paragraph's after-spacing,
            // down to where the next paragraph starts: border_style_variants' "left only", "right only"
            // and "left + right" paragraphs (1pt rules, Word's default 8pt after) draw their rules 8pt
            // past the last line in Word's reference, where "top + left + bottom" stops its left rule at
            // the bottom rule and leaves the after-spacing under it. Never past the region's foot.
            var ruled = height;
            if (!BorderStroke.Draws(borders.Bottom) &&
                (BorderStroke.Draws(borders.Left) || BorderStroke.Draws(borders.Right)))
            {
                ruled = Math.Max(height, Math.Min(height + lastAfter, contentBottom - top));
            }

            items.Add(new PlacedBorder(left, top, width, ruled, borders));

            // w:shadow on the box's right and bottom edges: a black band as thick as the edge beside
            // it, hugging the rule's outer face and stepped in by the opposite rule's width at its
            // start, the two meeting in the corner. Word-probed 2026-10-11 (_probe_shadow: grey single
            // rules of 1, 1.5, 3, 6 and 12pt and a 3pt double, read off the page): the band under a
            // 12pt rule is 24px of black where the rule is 26, runs from the left rule's INNER face to
            // the right band's outer one, and the right band from the top rule's inner face down to
            // the bottom band's foot; under the double it is the whole 9pt stack. A box flagged on its
            // top edge alone got none. Band and rule are both the DRAWN width: _probe_shadowbox
            // (2026-12-16) put a 1.5pt rule's band at 1.2pt, flush on the rule's 1.2pt, where the
            // declared width left a 0.3pt gap between them.
            var rightBand = borders.Right.Shadow
                ? (float) BorderStroke.DrawnStack(borders.Right)
                : 0f;
            var bottomBand = borders.Bottom.Shadow
                ? (float) BorderStroke.DrawnStack(borders.Bottom)
                : 0f;
            if (rightBand > 0 || bottomBand > 0)
            {
                var outerRight = left + width + (float) BorderStroke.DrawnStack(borders.Right);
                var outerBottom = top + height + (float) BorderStroke.DrawnStack(borders.Bottom);
                if (rightBand > 0)
                {
                    items.Add(new PlacedShading(outerRight, top, rightBand, outerBottom + bottomBand - top, "000000"));
                }

                if (bottomBand > 0)
                {
                    items.Add(new PlacedShading(left, outerBottom, outerRight - left, bottomBand, "000000"));
                }
            }

            // w:between rules each internal boundary; the box itself carries no edge there. Emitted after the
            // box so it paints over it, as a zero-height top-only border (the w:hr geometry).
            foreach (var betweenY in borderRunBetweens)
            {
                items.Add(
                    new PlacedBorder(
                        left,
                        betweenY,
                        width,
                        0,
                        new()
                        {
                            Top = run.BorderBetween
                        }));
            }

            // The bottom space and rule occupy flow: the cursor clears them before whatever follows, so the
            // box cannot overhang the next paragraph or the region bottom. Word ADDS this to the paragraph's
            // spacing-after rather than collapsing the two — probe R4 (12pt after plus a 6pt space) put the
            // following line 71px below its predecessor against control R7's 55px, a 16px difference that is
            // the border reserve, where a max() rule would have left the two identical.
            y += EdgeReserve(borders.Bottom, run.BorderBottomSpacePoints);

            borderRunProperties = null;
            borderRunBetweens.Clear();
        }

        // Content overflow or a column break: move to the next column, keeping the current page's items,
        // or start a new page when the last column is full. A region boundary ends any open border run —
        // Word closes the box at the break and reopens it on the next region, and closing here at least
        // keeps the box off the gap.
        void AdvanceColumnOrPage()
        {
            FlushBorderRun();
            if (currentColumn < columnCount - 1)
            {
                RecordColumnBottom();
                currentColumn++;
                y = columnTop;
                atRegionTop = true;
                lastAfter = 0;
                RefreshContentBottom();
                return;
            }

            FinishPage(false);
        }

        // keepAfter is how far past this paragraph's last line the page has to reach for it to keep with
        // what follows (w:keepNext) — see KeepAfter. Zero when it does not keep with next.
        // closingReserve is the bottom border's space and rule when this paragraph closes its border box
        // — see ClosingBorderReserve — which its last line has to fit above the bottom margin with.
        // afterAboveNotes is the space after that the last line has to fit above footnotes with (SpaceAboveNotes).
        void PlaceParagraph(ParagraphElement paragraph, float keepAfter = 0, float closingReserve = 0, float afterAboveNotes = 0)
        {
            var properties = paragraph.Properties;
            var dropCap = pendingDropCap;
            pendingDropCap = null;

            // A paragraph that does not continue the open border run closes it here — before any of this
            // paragraph's own items are appended, so the box cannot paint over the content that follows it.
            if (borderRunProperties is { } openRun &&
                !openRun.SharesBorderGroupWith(properties))
            {
                FlushBorderRun();
            }

            // The page this starts is a deliberate one, like a page break's, so it is kept even when all it
            // ends up holding is empty paragraphs: two empty page-break-before paragraphs in a row give Word
            // a blank page holding the first (COMPASS's stocktake report).
            if (properties.PageBreakBefore &&
                !AtPageTop)
            {
                FinishPage(nextPageExplicit: true);
            }

            // w:mirrorIndents resolves against the parity of the page the paragraph starts on, so the
            // substitution happens after the paragraph's own page break has landed it.
            paragraph = MirrorForPage(paragraph);
            properties = paragraph.Properties;

            // Space-before, collapsed with the previous paragraph's after (max, not sum) and dropped at a
            // region top, including when the line-level break below moves the paragraph. w:contextualSpacing
            // drops a paragraph's own half of the gap against a same-style neighbour (ParagraphGap).
            //
            // A paragraph opening its page with w:pageBreakBefore keeps the excess of its before over the
            // previous after in compatibility modes 14 and older (as after a section break, in every mode)
            // and nothing in mode 15 (_probe_pgbrk, _probe_pgbrk_m11/12/14/15: 36pt before sits 16.2pt down
            // after a 20pt after, 36pt after none, 0 after 50pt). A page opened by a w:br page break keeps
            // nothing in any mode. complex_spacing's Combination 6 is the corpus case.
            //
            // The drop is a *break* rule, not a top-of-box rule: Word keeps a leading space-before on the
            // document's first page (wordart-envelope's title sits its 20pt w:before down).
            // Word's paragraph-anchor reference is this pre-spacing position, moved below the previous
            // paragraph's kept space-after once the gap is known (see paragraphPreSpacingTops).
            paragraphPreSpacingTops[paragraph.Parsed] = y;
            paragraphColumns[paragraph.Parsed] = currentColumn;
            paragraphOpen = true;

            var atDocumentStart = bodies.Count == 0 &&
                                  items.Count == 0 &&
                                  currentColumn == 0 &&
                                  !opensWithFrame;
            var atSectionStart = AtPageTop &&
                                 currentPageSectionStart &&
                                 items.Count == 0;
            var atOwnPageBreak = AtPageTop &&
                                 properties.PageBreakBefore &&
                                 items.Count == 0 &&
                                 compatibility.KeepsSpacingBeforeAfterPageBreakBefore;

            // Where the space that is this paragraph's own starts, which goes with its first line past a float
            var ownTop = y;
            if (!atRegionTop || atDocumentStart)
            {
                var (keptAfter, keptBefore) = ParagraphGap.Between(lastAfter, lastContextual, lastStyleId, lastIsParagraph, properties);
                ownTop = y + keptAfter;
                paragraphPreSpacingTops[paragraph.Parsed] = ownTop;
                y += keptAfter + keptBefore;
            }
            else if (atSectionStart || atOwnPageBreak)
            {
                // The kept spacing is the EXCESS over the previous page's trailing after (see
                // pageCarriedAfter) — Word's after-then-excess flow carries across the break.
                y += ParagraphGap.Before(pageCarriedAfter, lastStyleId, lastIsParagraph, properties);
            }

            // Opening a border run reserves its top rule and w:space in the flow, so the box sits BELOW the
            // preceding paragraph instead of drawing back over it. Charged once per run, not per member —
            // probe group A's three-paragraph box measured exactly three lines plus ONE top space and ONE
            // bottom space. Like the bottom reserve this ADDS to the collapsed spacing-before rather than
            // merging with it (probe R3, 12pt before plus a 6pt space, put the line 70px down against
            // control R6's 54px). Reserving scales with the space as measured at 0 / 6 / 20pt: 3 / 14 / 45px
            // against a predicted 3.1 / 15.6 / 44.8.
            if (borderRunProperties == null &&
                properties.Borders is {HasAnyBorder: true} opening)
            {
                y += EdgeReserve(opening.Top, properties.BorderTopSpacePoints);
            }
            else if (properties.Borders is {HasAnyBorder: false, Top.HoldsSpace: true})
            {
                // No edge draws, so no box opens, but a none top still holds its space.
                y += (float) properties.BorderTopSpacePoints;
            }

            // A member that continues an open box under a w:between rule: the rule and its space on
            // either side take room of their own below the spacing just charged
            // (ParagraphProperties.BorderBetweenReservePoints), and the rule's foot is where it draws to.
            float? betweenRule = null;
            if (borderRunProperties != null &&
                properties.BorderBetweenReservePoints > 0)
            {
                betweenRule = y + (float) (properties.BorderBetweenReservePoints - properties.BorderBetweenSpacePoints);
                y += (float) properties.BorderBetweenReservePoints;
            }

            // A drop cap stands at the left of this paragraph's first lines, which are set its width and its
            // distance from the text narrower (DropCapCut); one hung in the margin stands left of the text
            // and narrows nothing. Its lines are its own paragraph's, measured as they are.
            IReadOnlyList<LaidOutLine>? capLines = null;
            var capWidth = 0f;
            var capSpace = 0f;
            var cut = default(DropCapCut);
            if (dropCap != null)
            {
                capLines = measurer.LayoutLineContents(dropCap, columnWidth);
                foreach (var capLine in capLines)
                {
                    capWidth = Math.Max(capWidth, capLine.Width);
                }

                capSpace = (float) dropCap.Properties.DropCapSpacePoints;
                if (dropCap.Properties.DropCap == DropCapPosition.Drop)
                {
                    cut = new(Math.Max(1, dropCap.Properties.DropCapLines), capWidth + capSpace);
                }
            }

            // Its lines, set beside the floats they come to, those anchored to it among them
            var obstaclesBefore = obstacles.Count;
            AddOwnWraps();
            var rows = new ParagraphRows(measurer, paragraph, columnWidth, obstacles, cut);
            rows.Start(0, ColumnLeft, y, y - ownTop);
            float? capBottom = null;
            var capPage = 0;

            // Columns are equal width, so the width available for alignment is constant even as a line spills
            // to the next column; the left edge is read per line, after any advance.
            var availableWidth = columnWidth - (float) properties.LeftIndentPoints - (float) properties.RightIndentPoints;

            // Paragraph-border box (w:pBdr): track the first line's top and last line's bottom so a single
            // border can be stroked around the whole paragraph. If it breaks across a column or page the
            // box would span the gap, so a break disables it.
            float? borderTop = null;
            var borderBroke = false;
            var paragraphItemsStart = items.Count;
            var paragraphItems = items;

            // The items of the paragraph's part in the column it has reached, and the top of that part where it
            // is not the paragraph's own: what the part's pictures are cut to (CutPictures).
            var partStart = items.Count;
            float? partTop = null;

            var lineIndex = 0;
            while (rows.Has(lineIndex))
            {
                // How many of the remaining lines fit in the current region. What the line has to get inside
                // the bottom margin depends on w:lineRule.
                //
                // AUTO has to fit its NATURAL box — the font's single-spaced pitch — and lets only the leading
                // an expanding multiple adds under the baseline (LaidOutLine.Overhang) hang past the margin; a
                // compressing multiple fits its whole box. Word-probed by sweeping the band across a line in
                // 0.1-2pt steps (_probe_fit*, 25 configurations of font, size 11-48pt, multiple 0.5-2.0 and
                // compatibility mode): every threshold lands within 0.4pt of min(box, natural box) — at 2.0 the
                // 48pt Aptos line needs 58.6pt of its 117.2pt box, at 0.5 the 24pt one its whole 14.6pt.
                //
                // Every other rule reserves the whole box: exact by definition, and atLeast too
                // (_probe_lastline_atleast_a/b/c: strict at 15.5pt and 21pt, and also at a declared 10pt that
                // loses to Calibri's natural 13.4277pt pitch, so the leniency belongs to the auto rule).
                //
                // Over footnotes there is no hanging past the margin: a line has to fit its whole box above
                // them, and a paragraph's last line the space after that its paragraph keeps against the
                // next. Word-probed 2026-12-24 (one-line paragraphs down a page with a one-line note, lowered
                // 5pt at a time, against the same page without): after 0, 12 and 30, a contextual 30 that
                // drops, and a double-spaced line each moved over where line, leading and kept space after
                // reached the note's separator; with no note on the page none of the three counted.
                //
                // The first line at a region top is always taken (nothing better to do than overflow it),
                // unless it is a note carried over that leaves it no room: the next page has it all.
                var reserveWholeBox = properties.LineSpacingRule != LineSpacingRule.Auto;
                var fit = 0;
                var probeY = y;

                // A line citing a footnote needs the note's separator and first line under it as well, and once it is in the note takes what it can of the rest (CommitFootnotes),
                // so the bottom the NEXT candidates see rises by the note — down to the citing line's
                // own bottom when the note overflows, which is what carries the lines after a long
                // note's reference to the next page (_probe_fn_f/_g).
                var probeBottom = contentBottom;
                var probeNotesEnd = LastNoteRow();
                while (rows.Has(lineIndex + fit))
                {
                    var candidate = rows.Line(lineIndex + fit);
                    probeY += rows.Above(lineIndex + fit);
                    var isLast = !rows.Has(lineIndex + fit + 1);
                    var reserved = reserveWholeBox ? candidate.Height : candidate.Height - candidate.Overhang;
                    var spaceAfter = isLast ? afterAboveNotes : 0;
                    var newNotes = NewFootnotes(candidate);
                    if (newNotes != null)
                    {
                        reserved = candidate.Height + spaceAfter + NoteMinimum(newNotes, probeNotesEnd);
                    }
                    else if (probeNotesEnd != null)
                    {
                        reserved = candidate.Height + spaceAfter;
                    }

                    // The line that closes a border box carries the box's bottom space and rule, and Word
                    // fits them with it: the whole line box and the reserve under it have to clear the
                    // bottom margin, whatever the line's spacing rule (Word-probed, a one-line paragraph slid
                    // down the page: exact at w:space 0, 12 and 24, in modes 12 and 15; on a three-line
                    // paragraph the reserve moved the last line, not the paragraph).
                    if (closingReserve > 0 &&
                        isLast)
                    {
                        reserved = Math.Max(reserved, candidate.Height) + closingReserve;
                    }

                    if (!(atRegionTop &&
                          fit == 0 &&
                          LastNoteRow() == null) &&
                        probeY + reserved > probeBottom)
                    {
                        break;
                    }

                    probeY += candidate.Height;
                    if (newNotes != null)
                    {
                        var total = NoteTotal(newNotes, ref probeNotesEnd);
                        probeBottom = probeY + spaceAfter + total > probeBottom + 0.01f ? probeY : probeBottom - total;
                    }

                    fit++;
                }

                // Keep-lines (w:keepLines) holds a whole paragraph together — if it will not all fit here it
                // moves to the next region intact. Otherwise widow/orphan control (Word's default) keeps at
                // least two lines together: one line alone at the top of the next region (widow → carry one
                // more line down to join it) or at the bottom of this one (orphan → move the paragraph).
                // Both apply only when a break actually falls (fit < remaining) and there is somewhere better
                // to move to (not already a region top).
                //
                // The two are settled in ORDER, the orphan check acting on what the widow carry left: a
                // three-line paragraph with room for two carries to one line here, then moves whole (Word's
                // 0/3 on business-plans/15's "Long-term Liabilities" bullet).
                var remaining = rows.Remaining(lineIndex, fit);

                // Keep with next: every remaining line fits, but what has to share the last line's page
                // does not. The break Word would take falls after this paragraph, where keep forbids it,
                // so it walks back into the paragraph: a break before the tail that keep-lines and the
                // widow/orphan rules allow — the last two lines carried over (one without widow
                // control), or the whole paragraph moved when splitting would orphan it. Moving it whole
                // needs a legal break before it: not a region top, where it has nowhere better to go, and
                // not the boundary with an element that keeps with it. Without one only a split that
                // leaves lines here is taken, and otherwise the keep is abandoned, as Word abandons a
                // chain it cannot rescue.
                if (keepAfter > 0 &&
                    fit == remaining &&
                    probeY + closingReserve + keepAfter > probeBottom)
                {
                    var kept = KeptLines(properties, remaining);
                    var canMove = !atRegionTop &&
                                  !(lineIndex == 0 &&
                                    keptBefore);
                    if (kept > 0 || canMove)
                    {
                        fit = kept;
                    }
                }

                if (!atRegionTop &&
                    fit < remaining)
                {
                    if (properties.KeepLines)
                    {
                        fit = 0;
                    }
                    else if (properties.WidowControl &&
                             remaining >= 2)
                    {
                        if (fit == remaining - 1)
                        {
                            fit = remaining - 2;
                        }

                        if (fit == 1)
                        {
                            fit = 0;
                        }
                    }
                }

                if (fit == 0)
                {
                    // A paragraph that has yet to start takes its floats with it
                    if (lineIndex == 0)
                    {
                        obstacles.ForgetFrom(obstaclesBefore);
                    }

                    AdvanceColumnOrPage();
                    partStart = items.Count;
                    if (lineIndex > 0)
                    {
                        partTop = y;
                    }
                    else
                    {
                        // The first line moved to a new region, so the paragraph's pre-spacing top —
                        // Word's paragraph-anchor reference — is the new region top, not where the
                        // cursor first sat (spacing-before is dropped at a region top).
                        paragraphPreSpacingTops[paragraph.Parsed] = y;
                        paragraphColumns[paragraph.Parsed] = currentColumn;
                        obstaclesBefore = obstacles.Count;
                        AddOwnWraps();

                        // A box the paragraph opens moves with it, and keeps its place in the flow: the
                        // top rule starts at the region's top and the text sits its width and w:space
                        // below, where the spacing-before is dropped. border_style_variants' second
                        // page opens on such a box: Word's rule is at the margin (72.8pt) and the text
                        // 11pt further down than a line set at the margin.
                        if (borderRunProperties == null &&
                            properties.Borders is {HasAnyBorder: true} carried)
                        {
                            y += EdgeReserve(carried.Top, properties.BorderTopSpacePoints);
                        }
                    }

                    rows.Start(lineIndex, ColumnLeft, y, lineIndex == 0 ? y - paragraphPreSpacingTops[paragraph.Parsed] : 0);
                    continue;
                }

                // The first line's region is now final: floats deferred to this anchor emit here, tagged
                // with the page the paragraph actually starts on. A drop cap's start where its paragraph does.
                if (lineIndex == 0)
                {
                    EmitDeferred(dropCap);
                    EmitDeferred(paragraph);
                }

                var drawShift = 0f;
                for (var offset = 0; offset < fit; offset++)
                {
                    var placedIndex = lineIndex + offset;
                    var row = rows.Line(placedIndex);
                    var isLastRow = !rows.Has(placedIndex + 1);
                    y += rows.Above(placedIndex);
                    // The column's left edge is read per line, so a paragraph spilling into the next column
                    // follows it.
                    var indentLeft = ColumnLeft + (float) properties.LeftIndentPoints;
                    var capInset = cut.Cuts(placedIndex) ? cut.Inset : 0f;

                    // The cap's top is the first line's (_probe_dropcap: its exact line and lowered
                    // w:position then set its baseline on line N's, 117.70 against 117.70 and 277.40
                    // against 278.00). Hung in the margin, its right edge is the text's left (12.62 to 72.08).
                    if (placedIndex == 0 &&
                        capLines != null)
                    {
                        var capLeft = dropCap!.Properties.DropCap == DropCapPosition.Margin ? indentLeft - capWidth - capSpace : indentLeft;
                        var capTop = y;
                        for (var capIndex = 0; capIndex < capLines.Count; capIndex++)
                        {
                            var capLine = capLines[capIndex];
                            var capBaseline = capTop + capLine.Ascent;
                            items.Add(new PlacedLine(capLeft, capTop, capLine.Width, capLine.Height, capBaseline, dropCap, capIndex, LineRuns(dropCap, capLine, capIndex, capLeft, OnWordPixel(capLeft)), MapImages(dropCap, capLine, capLeft, capBaseline)));
                            capTop += capLine.Height;
                        }

                        capBottom = capTop;
                        capPage = bodies.Count;
                    }

                    // One line at the full measure, and one on each side of a float it stands beside
                    var stretches = rows.Stretches(placedIndex);
                    var parts = stretches?.Count ?? 1;
                    var rowShift = drawShift;
                    var hasContent = false;
                    for (var part = 0; part < parts; part++)
                    {
                        var line = stretches?[part].Line ?? row;
                        var number = rows.Number(placedIndex) + part;
                        var lineCount = isLastRow && part == parts - 1 ? number + 1 : int.MaxValue;
                        var (lineLeft, textStart) = stretches is { } beside
                            ? LineStart(properties, beside[part], isLast: lineCount != int.MaxValue)
                            : LineStart(properties, PlacedAlignment(properties, number, lineCount), indentLeft + capInset, FirstLineIndentOffset(properties, number), availableWidth - FirstLineIndentOffset(properties, number) - capInset, line.Width);

                        // Paragraph shading (w:shd) fills the paragraph's column box behind the text, regardless
                        // of the text's own width or alignment — a centred title's band still spans the full
                        // column. Emitted before the line so it paints behind; one per line tiles into a band.
                        // Beside a float it fills the stretch the text has.
                        if (!string.IsNullOrEmpty(properties.BackgroundColorHex))
                        {
                            items.Add(Shading(properties.BackgroundColorHex, stretches?[part], indentLeft, y, availableWidth, line.Height));
                        }

                        var lineRuns = LineRuns(paragraph, line, number, lineLeft, textStart, stretches?[part].MarkerX);

                        // Line numbering (w:lnNumType): every counted body line carries its ordinal in
                        // the left margin, right-aligned DistancePoints left of the text column, at the
                        // line's own font. Suppressed paragraphs (w:suppressLineNumbers) neither draw nor count.
                        if (part == 0 &&
                            current.LineNumbers is { } lineNumbers &&
                            !properties.SuppressLineNumbers)
                        {
                            // w:start is the value BEFORE the first counted line — Word's UI "start
                            // at 1" writes w:start="0", and the references for start="1" number their
                            // first line 2 (count_by_5 marks lines 4/9/14/19, whose values are then
                            // 5/10/15/20).
                            lineNumberCount++;
                            var ordinal = lineNumbers.Start + lineNumberCount;
                            if (ordinal % Math.Max(1, lineNumbers.CountBy) == 0)
                            {
                                var reference = lineRuns.Length > 0 ? lineRuns[0].Properties : new();
                                var digitProperties = new RunProperties
                                {
                                    FontFamily = reference.FontFamily,
                                    FontSizePoints = reference.FontSizePoints
                                };
                                var digits = ordinal.ToString(CultureInfo.InvariantCulture);
                                var digitsWidth = measurer.MeasureRunWidth(digits, digitProperties);
                                lineRuns =
                                [
                                    new(ColumnLeft - (float) lineNumbers.DistancePoints - digitsWidth, digitsWidth, digits, digitProperties),
                                    .. lineRuns
                                ];
                            }
                        }

                        drawShift = rowShift;
                        var (drawnY, drawnHeight, drawnBaseline) = DrawnLine(line, y, y + line.Ascent, ref drawShift);
                        var placedLine = new PlacedLine(lineLeft, drawnY, line.Width, drawnHeight, drawnBaseline, paragraph, number, lineRuns, MapImages(paragraph, line, lineLeft, drawnBaseline))
                        {
                            ChangeBar = ChangeBar(paragraph, number, lineCount, lineRuns, line.Images, drawnY, drawnHeight, paragraphPreSpacingTops[paragraph.Parsed], properties.SpacingAfterPoints)
                        };
                        items.Add(placedLine);
                        items.AddRange(RevisionRules(line, placedLine));
                        hasContent |= placedLine.Images.Count > 0 || placedLine.Runs.Any(_ => !string.IsNullOrWhiteSpace(_.Text));
                    }

                    // The line is down: its footnotes open the column's area under it, its endnotes
                    // join the document-end list.
                    if (row.FootnoteReferenceIds != null || row.EndnoteReferenceIds != null)
                    {
                        CommitLineNotes(row, y + row.Height, isLastRow ? afterAboveNotes : 0);
                    }

                    // A deferred float anchored above this paragraph belongs to the page this line landed on —
                    // but only once a line with real content appears, so an empty spacer paragraph at a page
                    // boundary does not claim the float for the wrong page.
                    if (pendingFloats.Count > 0 &&
                        hasContent)
                    {
                        ResolvePendingFloats();
                    }

                    borderTop ??= y;
                    y += row.Height;
                    atRegionTop = false;
                }

                lineIndex += fit;
                if (rows.Has(lineIndex))
                {
                    // More lines remain — the paragraph breaks, so its border box would span the gap.
                    CutPartPictures(y);
                    AdvanceColumnOrPage();
                    partStart = items.Count;
                    partTop = y;
                    rows.Start(lineIndex, ColumnLeft, y, 0);
                    borderBroke = true;
                }
            }

            // A paragraph without a line, one that only ends a section, still has its floats
            EmitDeferred(dropCap);
            EmitDeferred(paragraph);

            // A paragraph shorter than its drop cap ends below the cap, so what follows starts clear of it.
            // Word wraps the next paragraph round the frame too; that is not modelled.
            if (capBottom is { } dropBottom &&
                bodies.Count == capPage &&
                y < dropBottom)
            {
                y = dropBottom;
            }

            // Fold this paragraph into the open border run, or open one. The box is NOT stroked here — its
            // bottom is only known once the run ends, so FlushBorderRun emits it. A paragraph that broke
            // across a region has no single box to contribute to and ends the run instead.
            if (!borderBroke &&
                borderTop is { } boxTop &&
                properties.Borders is {HasAnyBorder: true})
            {
                if (borderRunProperties == null)
                {
                    borderRunProperties = properties;
                    borderRunTop = boxTop;
                    borderRunWidth = availableWidth;
                    // Where the box's shading goes in, behind its lines. A paragraph whose first
                    // line was carried to a fresh page opens its box there, where the count taken
                    // on the page it left is no index into the new page's items.
                    borderRunItemsIndex = ReferenceEquals(paragraphItems, items) ? paragraphItemsStart : 0;
                }
                else if (properties.BorderBetween.IsVisible)
                {
                    // Continuing a run whose w:between is visible: rule the boundary just crossed. It sits a
                    // between-space below the previous member's last line (probe group F: with a 6pt space the
                    // green rule fell 11px/5.3pt under F1's line bottom at 150dpi).
                    borderRunBetweens.Add(betweenRule ?? borderRunBottom + (float) properties.BorderBetweenSpacePoints);
                }

                borderRunBottom = y;
            }
            else
            {
                FlushBorderRun();
                if (properties.Borders is {HasAnyBorder: false, Bottom.HoldsSpace: true})
                {
                    y += (float) properties.BorderBottomSpacePoints;
                }
            }

            CutPartPictures(y + (float) properties.SpacingAfterPoints);

            // An empty paragraph is a full-height spacer line AND carries its after-spacing into the
            // collapse with the next paragraph (measured against Word: two_columns' title/blank/body gap is
            // line + after + line + after, not line + after + line). It behaves like any other paragraph.
            lastAfter = (float) properties.SpacingAfterPoints;
            lastContextual = properties.ContextualSpacing;
            lastStyleId = ParagraphGap.StyleKey(properties);
            lastIsParagraph = true;
            paragraphOpen = false;

            void CutPartPictures(float bottom) =>
                CutParagraphPictures(items, partStart, paragraph, partTop ?? paragraphPreSpacingTops[paragraph.Parsed], bottom);

            // What the page's text keeps clear of from where this paragraph starts. The floats of a drop cap turn
            // none, nor do those of any text frame (Word-probed 2026-12-25: 100 by 60pt pictures and shapes).
            void AddOwnWraps() =>
                AddWraps(paragraph, paragraphPreSpacingTops[paragraph.Parsed]);

            void EmitDeferred(ParagraphElement? anchor)
            {
                if (anchor != null &&
                    anchorDeferredFloats.Remove(anchor.Parsed, out var deferredFloats))
                {
                    foreach (var deferred in deferredFloats)
                    {
                        EmitBodyFloatAt(deferred, paragraphPreSpacingTops[paragraph.Parsed]);
                    }
                }
            }
        }

        // Cuts the pictures in a paragraph's lines, from the item at `start` on, to the band the paragraph has on
        // the page: from where the space it keeps before it starts to where its space after ends, each part of
        // one that breaks to its own lines, and at the sides not at all. The line round a picture, its shadow and
        // the corners of a turned one are cut with it. Word-probed (Word 16, 2026-12-28, compatibility modes 12
        // and 15): a 12pt line round a picture shows over and under it as far as the paragraph's spacing goes and
        // over the paragraph's other lines, in an exact line too, and at a page's end it stops with the last line
        // there and starts with the first of the next page. A 45-degree picture in paragraphs spaced 0/0, 0/30 and
        // 30/0 had bands of 112.8, 142.6 and 143.0pt (_probe_rotclip).
        static void CutParagraphPictures(List<PlacedItem> items, int start, ParagraphElement paragraph, float top, float bottom)
        {
            for (var index = start; index < items.Count; index++)
            {
                if (items[index] is PlacedLine {Images.Count: > 0} line &&
                    ReferenceEquals(line.Paragraph, paragraph))
                {
                    items[index] = CutPictures(line, float.NegativeInfinity, top, float.PositiveInfinity, bottom);
                }
            }
        }

        // The same of pictures in a text box, which its text rectangle cuts on all four sides, and in a table's
        // cell, which cuts them at its box (CutCellPictures).
        static IReadOnlyList<PlacedItem> CutPictures(IReadOnlyList<PlacedItem> content, float left, float top, float right, float bottom)
        {
            List<PlacedItem>? cut = null;
            for (var index = 0; index < content.Count; index++)
            {
                if (content[index] is PlacedLine {Images.Count: > 0} line &&
                    CutPictures(line, left, top, right, bottom) is var shown &&
                    !ReferenceEquals(shown, line))
                {
                    cut ??= [.. content];
                    cut[index] = shown;
                }
            }

            return cut ?? content;
        }

        // The line with no more of its pictures than is inside a box; the line itself where they are all inside it.
        static PlacedLine CutPictures(PlacedLine line, float left, float top, float right, float bottom)
        {
            // A picture as tall as the line it stands in is inside it
            const float slack = 0.05f;
            PlacedImage[]? images = null;
            for (var index = 0; index < line.Images.Count; index++)
            {
                var image = line.Images[index];
                if (image.Reach is not { } reach)
                {
                    continue;
                }

                var drawn = (
                    Left: image.X - (float) reach.Left,
                    Top: image.Y - (float) reach.Top,
                    Right: image.X + image.Width + (float) reach.Right,
                    Bottom: image.Y + image.Height + (float) reach.Bottom);
                if (drawn.Left >= left - slack &&
                    drawn.Top >= top - slack &&
                    drawn.Right <= right + slack &&
                    drawn.Bottom <= bottom + slack)
                {
                    continue;
                }

                images ??= [.. line.Images];
                images[index] = Shown(image, Math.Max(drawn.Left, left), Math.Max(drawn.Top, top), Math.Min(drawn.Right, right), Math.Min(drawn.Bottom, bottom));
            }

            return images == null
                ? line
                : line with
                {
                    Images = images
                };
        }

        // keepAfter is how far past the table the page has to reach for its last row to keep with what
        // follows — see KeepAfter. Zero when that row does not keep with next.
        void PlaceTable(TableElement table, float keepAfter = 0)
        {
            foreach (var _ in PlaceTableSteps(table, keepAfter))
            {
            }
        }

        // PlaceTable as steps: one after each row measured, and one after each row placed.
        IEnumerable<int> PlaceTableSteps(TableElement table, float keepAfter)
        {
            // Floating tables take no flow space (PlaceFloatingTable); an empty table places nothing.
            if (table.Properties.IsFloating || table.Rows.Count == 0)
            {
                yield break;
            }

            var colCount = TableLayout.GetColumnCount(table);
            if (colCount == 0)
            {
                yield break;
            }

            foreach (var row in TableGeometrySteps(table, colCount, columnWidth))
            {
                yield return row;
            }

            var (colWidths, rowHeights) = TableGeometry(table, colCount, columnWidth);

            var tableWidth = 0f;
            foreach (var width in colWidths)
            {
                tableWidth += width;
            }

            var totalHeight = 0f;
            foreach (var height in rowHeights)
            {
                totalHeight += height;
            }

            var tableX = ComputeTableX(table, tableWidth);

            // The previous paragraph's after-spacing precedes the table (a table has no before-spacing to
            // collapse it with), and never applies at a region top. A contextual paragraph drops it
            // against the table's first paragraph (ParagraphGap.BeforeTable).
            if (!atRegionTop)
            {
                y += ParagraphGap.BeforeTable(lastAfter, lastContextual, lastStyleId, lastIsParagraph, table);
            }

            lastAfter = 0;
            // A table breaks the paragraph run, so a contextual paragraph after it does not collapse against
            // one before it.
            lastContextual = false;
            lastStyleId = null;
            lastIsParagraph = false;

            // A table that cannot fit where it stands AND has no move to rescue it flows row by row: one
            // taller than 110% of a column's content height, or one overrunning from a region top, where
            // every move below is a no-op (Excel's basic-business-invoice: a 774pt sheet on 734pt of A4
            // content, two pages). Fit is TableFitsHere's. A table that merely misses the space LEFT goes
            // to the routing below instead. So does a sheet broken by hand, whether it fits or not.
            if (totalHeight > contentHeight * 1.10f ||
                (atRegionTop &&
                 !TableFitsHere(totalHeight)) ||
                table.Properties.IsSheetGrid && table.Rows.Any(_ => _.StartsPage))
            {
                foreach (var row in PlaceTableRowByRowSteps(table, colWidths, rowHeights, colCount, tableX, tableWidth, keepAfter))
                {
                    yield return row;
                }

                yield break;
            }

            // An exact-height row is a verbatim box Word never lets cross the margin — and it never lifts
            // the rows BEFORE it either: a table carrying one that misses the hard remainder flows row by
            // row, keeping the rows that fit and moving the exact row that does not, whole
            // (table_layout_tall_row: the 80pt company row stays on page 1 and the 530pt letter row opens
            // page 2). Ahead of the slack-tolerant routing below, whose 2% would let a 610pt table into a
            // 600pt remainder.
            if (!atRegionTop &&
                HasExactRow(table) &&
                totalHeight > contentBottom - y)
            {
                foreach (var row in PlaceTableRowByRowSteps(table, colWidths, rowHeights, colCount, tableX, tableWidth, keepAfter))
                {
                    yield return row;
                }

                yield break;
            }

            // A table that merely does not fit the space left ALSO flows row by row — Word's own behaviour
            // (probed: _probe_cantsplit_fit_off splits the boundary row 13/7 where the whole-table move put
            // all 20 lines overleaf; LibreOffice's SwTabFrame::Split deadline is likewise the remaining
            // area). PlaceSplitRow's acceptance test turns a pathological split back into a whole-row move.
            if (!atRegionTop &&
                !TableFitsHere(totalHeight))
            {
                foreach (var row in PlaceTableRowByRowSteps(table, colWidths, rowHeights, colCount, tableX, tableWidth, keepAfter))
                {
                    yield return row;
                }

                yield break;
            }

            // A declared row FLOOR is strict against the hard bottom on the whole-table path too, as it is
            // on the row-by-row path: Word moves a 30pt atLeast floor out of a 24pt remainder
            // (_probe_floorfit_enddoc, and _single/_last/_mid), which the slack below would keep. Only the
            // declared heights are tested, so content keeps the slack. After the row-by-row routing, so a
            // long floored table still flows from where it stands.
            if (!atRegionTop &&
                DeclaredRowFloors(table) > contentBottom - y)
            {
                AdvanceColumnOrPage();
            }

            // Keep with next on rows (see KeepAfter): a table that fits where it stands still breaks when a
            // kept run of its rows — the last one taking what follows the table with it — does not, so it
            // is placed row by row, where each run is settled at the break Word walks back to.
            if (!KeptRowsFit(table, colWidths, rowHeights, keepAfter))
            {
                foreach (var row in PlaceTableRowByRowSteps(table, colWidths, rowHeights, colCount, tableX, tableWidth, keepAfter))
                {
                    yield return row;
                }

                yield break;
            }

            // A table only reaches here when it fits where it stands (TableFitsHere), so it is placed whole.
            for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                items.Add(BuildRow(y, table, rowIndex, colWidths, rowHeights, colCount, tableX, tableWidth, false));
                ResolvePendingFloats();
                CommitRowNotes(table.Rows[rowIndex], y + rowHeights[rowIndex]);
                y += rowHeights[rowIndex];
                atRegionTop = false;
                yield return rowIndex;
            }
        }

        // Whether a table of this height fits from the cursor. Word's fit is strict: a row stays on the page
        // only while its whole box — top padding, full lines, the last paragraph's after-spacing and the
        // bottom padding — clears the bottom margin, and a table fits when its rows do. Word-probed with a
        // borderless table slid down the page: the row's bottom on the margin exactly with no padding, with
        // 20pt of bottom padding or after-spacing, and as the last of three rows, in modes 12 and 15; a
        // three-line row's first fragment needed its first line and its padding (COMPASS's stocktake
        // report is the corpus case).
        //
        // A spreadsheet grid is fitted the same way. It kept a 2-4% slack while its rows were only an
        // approximation of Excel's; they are Excel's printed heights now (ExcelRowHeights), and Excel
        // moves a row that does not fit: basic-business-invoice's 737.2pt of rows on a 733.9pt page
        // print on two pages, the slack had kept them on one.
        bool TableFitsHere(float totalHeight) =>
            y + totalHeight <= contentBottom;

        // The sum of a table's declared w:trHeight boxes, in points — the floors (atLeast) and exact
        // boxes Word never lets spill past the bottom margin, whatever the content inside them does.
        // Each box carries the row's margins as TableLayout.DeclaredRowHeight resolves them.
        static float DeclaredRowFloors(TableElement table)
        {
            var total = 0f;
            foreach (var row in table.Rows)
            {
                if (TableLayout.DeclaredRowHeight(row, table.Properties) is { } declared)
                {
                    total += declared;
                }
            }

            return total;
        }

        // A table taller than a column, placed row by row. A row that will not fit is split
        // (PlaceSplitRow) or moves whole to the next region. w:tblHeader rows are re-emitted after each
        // break. A trailing run of empty rows is carried like any other row, not absorbed:
        // Word moves a 100pt row holding only an empty
        // paragraph onto the next page with its height honoured (_probe_trail2_para: the paragraph after the
        // table starts at 174.72pt, where absorption predicts 75.36), and LibreOffice has no absorption rule.
        IEnumerable<int> PlaceTableRowByRowSteps(TableElement table, float[] colWidths, float[] rowHeights, int colCount, float tableX, float tableWidth, float keepAfter)
        {
            // A page breaks between the rows of a vertical merge as between any others, and the merged cell
            // carries on overleaf: Word fits each of its rows by itself, 1pt over the margin moving one
            // as it does a plain row, splits one that is cut by the page's foot, and pours the merged text
            // through the parts of the cell from page to page. Word-probed (_probe_merge*, compatibility
            // modes 12 and 15 alike, 2026-12-23: 200pt pages of 20pt lines): ten rows merged beside eight
            // lines of text, six of them on the first page, show six lines there and two overleaf.
            // OpenMerge follows each merge down its rows, and what a merge's last row has to grow by depends
            // on where the breaks fell (RegrowRows), so the row heights are this placing's own to change.
            //
            // Excel breaks its pages between a merge's rows too, but prints the merge's text once, where the
            // whole merge puts it, cut at the page's foot: a sheet has rules of its own (ResumeMerges).
            List<OpenMerge>? merges = null;
            var tableHeights = rowHeights;
            if (!table.Properties.IsSheetGrid &&
                table.Rows.Any(IsMergeContinuation))
            {
                merges = [];
                rowHeights = [.. rowHeights];
            }

            // A document's header rows are the ones a table opens with. A sheet's print titles may stand
            // below other rows, as nearly every template's column headings do under its banner, and head
            // the pages after their own.
            var firstHeader = 0;
            if (table.Properties.IsSheetGrid)
            {
                while (firstHeader < table.Rows.Count &&
                       !table.Rows[firstHeader].IsHeader)
                {
                    firstHeader++;
                }
            }

            var headerEnd = firstHeader;
            while (headerEnd < table.Rows.Count &&
                   table.Rows[headerEnd].IsHeader)
            {
                headerEnd++;
            }

            // From compatibility mode 15 a merge that starts in the repeated rows takes the rows it runs
            // down into with it: Word repeats three rows where only the first is flagged and its first cell
            // is merged down all three (_probe_merge4; mode 12 repeats the one row and prints the merged
            // text over the rows after it).
            while (merges != null &&
                   compatibility.RepeatsRowsMergedWithHeader &&
                   headerEnd > 0 &&
                   headerEnd < table.Rows.Count &&
                   IsMergeContinuation(table.Rows[headerEnd]))
            {
                headerEnd++;
            }

            // Header rows that leave a page no room for the row after them, or for a first line of it where
            // it can split, are not repeated at all: Word sets ten header rows that fill the page once, and
            // the rows after them from the top of the next, and repeats nine with one row under them
            // (_probe_merge5, merged or not). Repeated, they would send every row after them off the paper.
            // A sheet's are left out the same way, which is unprobed.
            if (headerEnd > firstHeader &&
                headerEnd < table.Rows.Count)
            {
                // A row of nothing but merged cells has no height of its own.
                var following = headerEnd;
                while (following < table.Rows.Count - 1 &&
                       rowHeights[following] <= 0)
                {
                    following++;
                }

                var room = rowHeights[following];
                if (CanSplitRow(table, table.Rows[following]))
                {
                    room = Math.Min(room, minFragmentHeight);
                }

                if (rowHeights[firstHeader..headerEnd].Sum() + room > contentHeight)
                {
                    headerEnd = firstHeader;
                }
            }

            var headers = firstHeader..headerEnd;

            for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                // Before the row rather than after it: a row ends in one of three places below.
                yield return rowIndex;

                var rowHeight = rowHeights[rowIndex];
                var row = table.Rows[rowIndex];

                // A page break put into a sheet by hand, unless the page has just broken there anyway.
                var broke = false;
                if (!atRegionTop &&
                    rowIndex > 0 &&
                    row.StartsPage)
                {
                    BreakTable(table, merges, colWidths, rowHeights, colCount, rowIndex);
                    broke = true;
                }

                // Keep with next: where a row starts a kept run — it keeps with the row below, and the row
                // above does not keep with it — the run has to fit, past the last row taking what the table
                // keeps with. If it does not, the break lands here, before the run, rather than inside it:
                // the nearest legal break before the one Word would otherwise take.
                // The first row's break is the table's own boundary, legal unless what precedes keeps
                // with the table.
                if (!atRegionTop &&
                    RowKeeps(row) &&
                    (rowIndex == 0 ? !keptBefore : !RowKeeps(table.Rows[rowIndex - 1])) &&
                    y + KeptRun(table, colWidths, rowHeights, rowIndex, keepAfter) > contentBottom)
                {
                    BreakTable(table, merges, colWidths, rowHeights, colCount, rowIndex);
                    broke = true;
                }

                // A row taller than a whole empty region cannot be rescued by moving it, so Word splits it
                // at a line boundary and continues it overleaf. A row that merely misses the space left is
                // split too — EXCEPT a w:hRule="exact" one, a verbatim box (ECMA-376 §17.4.81) Word carries
                // whole (table_layout_tall_row's 80pt and 530pt rows land on two pages).
                // Fit against the remainder is EXACT, with no slack (LibreOffice's split deadline is likewise
                // the remaining area, widorp.cxx:134/157): on a 1216-row table over 52 landscape pages, 2%
                // slack (9.6pt against a 17.7pt row) kept a boundary row 1.5pt past the margin where Word
                // moves it, a page lost by the table's end. The height is the row's FULL height, an atLeast
                // floor included: Word moves a floored row whose floor misses the space whatever its content
                // does (_probe_floorfit_single/_last/_mid/_enddoc).
                //
                // A row of a merge is fitted as strictly, in Word (above) and in Excel alike:
                // weekly-lesson-planner's two-row label merge, 5pt past the margin, prints overleaf.
                var overflows = y + rowHeight > contentBottom;
                var doesNotFitHere = !atRegionTop &&
                                     overflows &&
                                     !TableHeightCalculator.IsPinnedExact(row);

                // A row that only the text of a merge ending in it makes taller than a region can still be
                // moved, and that text runs on from there (below).
                var oversize = rowHeight > contentHeight &&
                               !(merges != null &&
                                 OwnRowHeight(table, rowIndex, colWidths, colCount) <= contentHeight);

                // A fit-triggered split may be rejected (the fragment placed in the remainder must
                // genuinely split — see PlaceSplitRow), falling through to the move-whole path below. An
                // oversize row has no such escape: moving it cannot rescue it, so its split always stands.
                if ((oversize || doesNotFitHere) &&
                    CanSplitRow(table, row) &&
                    PlaceSplitRow(table, rowIndex, colWidths, rowHeights, tableHeights, colCount, tableX, tableWidth, headers, allowReject: !oversize, merges))
                {
                    continue;
                }

                // The move mirrors EnsureSpaceFor with the same floor-strict fit as the trigger above.
                if (!atRegionTop &&
                    !oversize &&
                    overflows)
                {
                    BreakTable(table, merges, colWidths, rowHeights, colCount, rowIndex);
                    broke = true;
                }

                if (broke)
                {
                    RepeatHeaders(table, merges, colWidths, tableHeights, colCount, tableX, tableWidth, headers, rowIndex);
                }

                if (merges != null)
                {
                    if (broke)
                    {
                        RegrowRows(table, merges, colWidths, rowHeights, colCount, rowIndex);
                        rowHeight = rowHeights[rowIndex];
                    }

                    // The text of a merge that ends in this row may be more than the page has left even now.
                    // It runs on overleaf, w:cantSplit or not: that holds the row's own cells together,
                    // and in mode 15 Word splits such a row where no page holds it whole (_probe_merge2:
                    // thirty lines merged down three rows; mode 12 cuts them off at the paper's edge).
                    if (y + rowHeight > contentBottom &&
                        !TableHeightCalculator.IsPinnedExact(row) &&
                        (CanSplitRow(table, row) ||
                         rowHeight > OwnRowHeight(table, rowIndex, colWidths, colCount) + 0.01f))
                    {
                        PlaceSplitRow(table, rowIndex, colWidths, rowHeights, tableHeights, colCount, tableX, tableWidth, headers, allowReject: false, merges);
                        continue;
                    }
                }

                var placed = BuildRow(y, table, rowIndex, colWidths, rowHeights, colCount, tableX, tableWidth, false, resumeMerges: broke && table.Properties.IsSheetGrid, merges);
                if (broke &&
                    table.Properties.IsSheetGrid &&
                    items is [.., PlacedTableRow {IsRepeatedHeader: true}])
                {
                    placed = UnderHeaders(placed, BuildRow(y, table, headerEnd, colWidths, rowHeights, colCount, tableX, tableWidth, false));
                }

                items.Add(placed);
                ResolvePendingFloats();
                CommitRowNotes(row, y + rowHeight);
                y += rowHeight;
                atRegionTop = false;
                CloseMerges(table, merges, colWidths, rowHeights, colCount, rowIndex, y);
            }
        }

        // The w:tblHeader rows again, above row `nextRow` at the top of the page it has moved to, at the
        // heights they have in the table whole: a header row may itself have been split.
        void RepeatHeaders(TableElement table, List<OpenMerge>? merges, float[] colWidths, float[] tableHeights, int colCount, float tableX, float tableWidth, Range headers, int nextRow)
        {
            // Not while a merge that starts in them still has text to bring over, which stands where theirs
            // would: Word leaves them out there and repeats them once the text is all placed
            // (_probe_merge4, mode 12: nine lines merged down eleven rows from a header row, five of them on
            // the first page, against three lines down nine). From mode 15 the rows repeated take in the
            // whole of the merge.
            var (first, end) = (headers.Start.Value, headers.End.Value);
            if (nextRow < end ||
                merges != null &&
                merges.Exists(_ => _.Head < end &&
                                   _.Start != null))
            {
                return;
            }

            var foot = y + tableHeights[first..end].Sum();
            for (var headerIndex = first; headerIndex < end; headerIndex++)
            {
                var header = BuildRow(y, table, headerIndex, colWidths, tableHeights, colCount, tableX, tableWidth, true, resumeMerges: table.Properties.IsSheetGrid && headerIndex == first);

                // A sheet's title rows may be part of a merge that runs on into rows not repeated
                if (table.Properties.IsSheetGrid &&
                    header.Cells.Any(_ => _.Y + _.Height > foot + 0.01f))
                {
                    header = header with
                    {
                        Cells = [.. header.Cells.Select(_ => _.Y + _.Height > foot + 0.01f ? CutCell(_, _.Y, foot) : _)]
                    };
                }

                items.Add(header);
                y += tableHeights[headerIndex];
                atRegionTop = false;
            }
        }

        // A sheet's row under its repeated title rows, with the rule the titles have under them. The grid
        // hands a row's bottom edge down to the row beneath, whose fill would cover it
        // (SheetGridBuilder.HandEdgesDown), so the titles' is the top edge of the row they stand over in
        // the sheet, and is drawn again as the top of the row they stand over here.
        static PlacedTableRow UnderHeaders(PlacedTableRow row, PlacedTableRow headed)
        {
            var cells = row.Cells.ToList();
            for (var index = 0; index < cells.Count; index++)
            {
                var cell = cells[index];
                if (cell.Borders?.Top is not {IsVisible: true} &&
                    headed.Cells.FirstOrDefault(_ => _.X <= cell.X + 0.01f &&
                                                     _.X + _.Width >= cell.X + cell.Width - 0.01f)?.Borders?.Top is {IsVisible: true} edge)
                {
                    cells[index] = cell with
                    {
                        Borders = (cell.Borders ?? new()) with
                        {
                            Top = edge
                        }
                    };
                }
            }

            return row with
            {
                Cells = cells
            };
        }

        // A row's height without what a merge ending in it adds.
        float OwnRowHeight(TableElement table, int rowIndex, float[] colWidths, int colCount) =>
            TableHeightCalculator.WithEdges(table, colCount, rowIndex, TableHeightCalculator.OwnRowHeight(table, rowIndex, colWidths, measurer), addInteriorBorders: true);

        // Whether any cell of the row continues a vertical merge from the row above.
        static bool IsMergeContinuation(TableRow row)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Properties.VerticalMerge == VerticalMergeType.Continue)
                {
                    return true;
                }
            }

            return false;
        }

        // Whether a row may be split across pages. w:cantSplit says it may not, and Word honours it even
        // when splitting is the only way to show the content: a
        // cantSplit row taller than any page overflows the content area and clips at the paper edge rather
        // than continuing overleaf (Word-probed, _probe_cantsplit_tall_on — the flagged row ran to 791.5pt
        // on a 792pt page and the following paragraph was alone on page 2, where the unflagged control
        // split 53/17). Falling through to the move-whole path reproduces that. A row of a merge splits as
        // any other does, the merged cell with it, except in a sheet, whose rows Excel never splits.
        static bool CanSplitRow(TableElement table, TableRow row)
        {
            if (row.CannotSplit)
            {
                return false;
            }

            if (!table.Properties.IsSheetGrid)
            {
                return true;
            }

            foreach (var cell in row.Cells)
            {
                if (cell.Properties.VerticalMerge != VerticalMergeType.None)
                {
                    return false;
                }
            }

            return true;
        }

        // Places a row too tall for one page as a run of fragments, breaking at line boundaries inside its
        // cells. Each fragment fills the space left on its page and the row continues at the top of the next,
        // with w:tblHeader rows re-emitted above each continuation exactly as an unsplit row's break does.
        //
        // With allowReject, a first fragment offered only the REMAINDER of a region must genuinely split to
        // stand: some cell has to continue overleaf, and what was placed has to fit the space. Otherwise the
        // split is rejected — nothing is emitted, false comes back, and the caller moves the row whole. This
        // is LibreOffice's lcl_RecalcSplitLine acceptance. It keeps a cell whose content cannot break (a
        // nested table, which LayoutCellFragment places whole) from being force-placed over the remainder,
        // and a row whose floor alone misses from being cut to a stub. A fragment built after the sliver
        // advance is exempt: it has a whole region, and a non-continuing fragment there is the carried-whole-
        // row case (_probe_trail2_nested: authored floor honoured at the region top).
        //
        // A merge the row is part of is cut with it: its part on the page ends at the fragment's foot. Only
        // the merge's last row owes its text any room (BuildRowFragment).
        bool PlaceSplitRow(TableElement table, int rowIndex, float[] colWidths, float[] rowHeights, float[] tableHeights, int colCount, float tableX, float tableWidth, Range headers, bool allowReject, List<OpenMerge>? merges)
        {
            var row = table.Rows[rowIndex];
            var starts = new CellSplitPoint?[row.Cells.Count];
            for (var cellIndex = 0; cellIndex < starts.Length; cellIndex++)
            {
                starts[cellIndex] = default(CellSplitPoint);
            }

            // A row whose atLeast FLOOR is taller than a whole region is not split by it: Word moves it
            // to a fresh page and cuts it there at the region's height, dropping the rest of the floor,
            // and the next row starts overleaf. The height is the whole region's even under repeated
            // header rows, which it then overruns the bottom margin by. XPS-read on _probe_rowsplit
            // (2026-11-01, 6pt rules): floors of 1000 and 1200pt both draw 648.1pt rule to rule on a
            // 648pt region, and 648.1 again under a 31pt repeated header, ending 31pt past the margin.
            var floorOversize = !row.IsExactHeight &&
                                TableLayout.DeclaredRowHeight(row, table.Properties) is { } rowFloor &&
                                rowFloor > contentHeight;

            // A row that only the text of a merge ending in it makes too tall is no stub where all of its
            // own cells fit: Word sets the row's one line on the page's last (_probe_merge5, three rows
            // merged beside seven lines, with three lines of the page left) and carries on the merged text.
            var smallest = minFragmentHeight;
            if (merges is {Count: > 0})
            {
                smallest = Math.Min(smallest, OwnRowHeight(table, rowIndex, colWidths, colCount));
            }

            var isFirstFragment = true;
            while (true)
            {
                // A sliver at the bottom of a page holds nothing useful, so start the fragment on the next
                // region rather than emitting a stub. minFragmentHeight is one generous line.
                var advanced = false;
                if (!atRegionTop &&
                    (contentBottom - y < smallest ||
                     isFirstFragment && floorOversize))
                {
                    BreakTable(table, merges, colWidths, rowHeights, colCount, rowIndex);
                    advanced = true;
                }

                // w:tblHeader rows re-emit above every fragment that follows a break — the continuations, and
                // ALSO a first fragment the sliver advance just carried to a fresh region, as EnsureSpaceFor's
                // break does on the unsplit path (business-plans/13's continuation pages).
                // Snapshotted BEFORE the repeat below: repeated headers do not stop the row after them being
                // one CARRIED WHOLE TO A FRESH REGION, which is when BuildRowFragment honours the w:trHeight
                // floor (business-plans/13's page 20: 21.6pt, not 11pt content).
                var carriedToRegionTop = atRegionTop;
                if (!isFirstFragment || advanced)
                {
                    RepeatHeaders(table, merges, colWidths, tableHeights, colCount, tableX, tableWidth, headers, rowIndex);
                }

                if (advanced &&
                    merges != null)
                {
                    RegrowRows(table, merges, colWidths, rowHeights, colCount, rowIndex);
                }

                var available = isFirstFragment && floorOversize
                    ? contentHeight
                    : Math.Max(smallest, contentBottom - y);
                var (fragment, continuations, height, usedHeight, hosted) = BuildRowFragment(y, table, rowIndex, colWidths, colCount, tableX, tableWidth, starts, available, isFirstFragment, carriedToRegionTop, merges);

                var finished = true;
                foreach (var continuation in continuations)
                {
                    if (continuation != null)
                    {
                        finished = false;
                        break;
                    }
                }

                // The acceptance test. Nothing has been emitted yet on this path (no advance, so no header
                // re-emission either), so rejection leaves the cursor untouched for the caller's move.
                if (allowReject &&
                    isFirstFragment &&
                    !advanced &&
                    (finished || usedHeight > available + 0.5f))
                {
                    return false;
                }

                // A row with a declared height splits only where that height fits the space left: the
                // floor is owed to the row's first piece, and a remainder too short for it sends the
                // whole row on however much of its content would have fitted. Word-probed
                // (_probe_floorsplit_*: twelve one-line paragraphs, 240pt, in a one-cell row): with 68pt
                // left the row splits 3/9 under no floor and under a 40pt one, and moves whole under a
                // 100pt floor; with 128pt left the 100pt-floored row splits 6/6. business-plans/15 opens
                // its seventh page on such a row.
                if (allowReject &&
                    isFirstFragment &&
                    !advanced &&
                    TableLayout.DeclaredRowHeight(row, table.Properties) is { } declaredHeight &&
                    declaredHeight > contentBottom - y + 0.5f)
                {
                    return false;
                }

                // A row the sliver advance carried to a fresh region, and which that region holds whole,
                // was not split at all: it is an ordinary row at the head of its page and is placed as
                // one: a fragment closes itself with a bottom rule of its own (BuildRowFragment), which an
                // unsplit row does not pay. Read off Word's XPS (copies of table_multipage and
                // header_row_repeat/01): the first row of a continuation page is pitched as every other
                // row, 28.2pt behind 3pt rules where a fragment makes 31.0, and 25.8 behind 0.5pt against 26.0.
                if (isFirstFragment &&
                    advanced &&
                    finished &&
                    !floorOversize)
                {
                    items.Add(BuildRow(y, table, rowIndex, colWidths, rowHeights, colCount, tableX, tableWidth, false, merges: merges));
                    ResolvePendingFloats();
                    CommitRowNotes(table.Rows[rowIndex], y + rowHeights[rowIndex]);
                    y += rowHeights[rowIndex];
                    atRegionTop = false;
                    CloseMerges(table, merges, colWidths, rowHeights, colCount, rowIndex, y);
                    return true;
                }

                items.Add(fragment);
                foreach (var merge in hosted)
                {
                    merge.Host = fragment;
                    if (!merges!.Contains(merge))
                    {
                        merges.Add(merge);
                    }
                }

                ResolvePendingFloats();
                CommitRowNotes(table.Rows[rowIndex], y + height);
                var fragmentTop = y;
                y += height;
                atRegionTop = false;

                // The rule the fragment closed itself with, which its cells stand above (BuildRowFragment).
                var closingEdge = TableHeightCalculator.IsPinnedExact(row)
                    ? 0f
                    : TableHeightCalculator.HorizontalBorderWidth(table, colCount, rowIndex, top: false);

                if (finished)
                {
                    if (merges != null)
                    {
                        rowHeights[rowIndex] = height;
                    }

                    CloseMerges(table, merges, colWidths, rowHeights, colCount, rowIndex, y, closingEdge);

                    // The fragment that ends the row closed itself with its own rule, and the next row
                    // opens on that same rule rather than drawing its own under it: _probe_rowsplit's
                    // split row ends overleaf on ONE 6pt rule (378.05-384.05) before the next row.
                    if (rowIndex < table.Rows.Count - 1)
                    {
                        y -= closingEdge;
                    }

                    if (merges is {Count: > 0})
                    {
                        rowHeights[rowIndex] = y - fragmentTop;
                        RegrowRows(table, merges, colWidths, rowHeights, colCount, rowIndex + 1);
                    }

                    return true;
                }

                starts = continuations;
                isFirstFragment = false;
                CutMerges(table, merges, colWidths, rowHeights, colCount, rowIndex, y, closingEdge);
                AdvanceColumnOrPage();
            }
        }

        // One fragment of a split row: the same geometry as BuildRow, but each cell lays out only what fits in
        // <paramref name="available"/> starting from its own carried split point. Every fragment draws its
        // whole box, split edges included (FragmentBorders).
        //
        // The part of a merge is drawn once the fragment stands (CutMerges, CloseMerges); the merges whose
        // part on this page opens here come back in Hosted. The merge's last row alone makes room for its
        // text, as an unsplit one grows for it: Word-probed (_probe_merge2, nine lines merged down five
        // rows from the fifth line of a ten-line page), the last row takes the page's last two lines, its
        // own cell done on the first, and the merge's other three go overleaf. In any other row the
        // merged text only shows what the row's own cells leave it (_probe_merge3: 15pt under a cut row
        // took no more of its 10pt lines).
        (PlacedTableRow Row, CellSplitPoint?[] Continuations, float Height, float ContentHeight, List<OpenMerge> Hosted) BuildRowFragment(
            float rowY,
            TableElement table,
            int rowIndex,
            float[] colWidths,
            int colCount,
            float tableX,
            float tableWidth,
            CellSplitPoint?[] starts,
            float available,
            bool isFirstFragment,
            bool atRegionStart,
            List<OpenMerge>? merges)
        {
            var row = table.Rows[rowIndex];
            var hosted = new List<OpenMerge>();
            var cells = new List<PlacedCell>();
            var continuations = new CellSplitPoint?[row.Cells.Count];
            var cellX = tableX + LeadingGridWidth(colWidths, row.GridBefore);
            var gridColIndex = row.GridBefore;
            var usedHeight = 0f;
            var anyContinues = false;
            var dataBars = new List<CellDataBar?>(row.Cells.Count);

            // A fragment pays for its own horizontal edges, exactly as TableHeightCalculator's collapse pass
            // charges an unsplit row for its outer top and bottom: Word draws each edge on the boundary and
            // insets the content below it, so the edges come out of what the cells have to fill — on every
            // fragment, since Word closes each with a rule and reopens the next with another
            // (_probe_cantsplit_tall_off: 648pt of region against 12pt lines holds Word's 53, not 54). An
            // exact row is exempt, its height verbatim against borders as against content (§17.4.81).
            var chargesEdges = !TableHeightCalculator.IsPinnedExact(row);
            var topEdge = chargesEdges ? TableHeightCalculator.TopEdgeReserve(table, colCount, rowIndex) : 0f;
            var bottomEdge = chargesEdges ? TableHeightCalculator.HorizontalBorderWidth(table, colCount, rowIndex, top: false) : 0f;
            var horizontalEdges = topEdge + bottomEdge;

            for (var cellIndex = 0;
                 cellIndex < row.Cells.Count &&
                 gridColIndex < colCount;
                 cellIndex++)
            {
                var cell = row.Cells[cellIndex];
                var span = cell.Properties.GridSpan;

                var cellWidth = 0f;
                for (var offset = 0;
                     offset < span &&
                     gridColIndex + offset < colCount;
                     offset++)
                {
                    cellWidth += colWidths[gridColIndex + offset];
                }

                var boxX = CellLeft(table, tableX, tableWidth, cellX, cellWidth);
                if (merges != null &&
                    MergeAt(merges, table, cell, rowIndex, gridColIndex) is var (spanned, merge) &&
                    spanned)
                {
                    if (merge is {Host: null})
                    {
                        merge.From = rowIndex;
                        merge.X = boxX;
                        merge.Top = rowY;
                        merge.Width = cellWidth;
                        merge.CellIndex = cells.Count;
                        hosted.Add(merge);
                    }

                    if (merge is {Start: not null} &&
                        merge.Last == rowIndex)
                    {
                        var part = BuildMergePart(merge, table, colWidths, [], colCount, rowIndex, rowY + available, bottomEdge, cut: true);
                        continuations[cellIndex] = part.Continuation;
                        anyContinues |= part.Continuation != null;
                        usedHeight = Math.Max(usedHeight, part.Foot - rowY - horizontalEdges);
                    }

                    cellX += cellWidth;
                    gridColIndex += span;
                    continue;
                }

                var padding = TableLayout.GetEffectivePadding(cell.Properties, table.Properties, row);
                var borders = FragmentBorders(cell, table, rowIndex, gridColIndex, colCount, row);
                var drawn = TableLayout.DrawnCellBorders(cell.Properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);
                var start = starts[cellIndex];
                if (start == null)
                {
                    // This cell finished on an earlier fragment; it still draws its box and sides.
                    cells.Add(new(boxX, rowY, cellWidth, available, cell.Properties.BackgroundColorHex, drawn, [], BottomEdgeInset: bottomEdge, Diagonals: cell.Properties.Diagonals));
                    dataBars.Add(null);
                    cellX += cellWidth;
                    gridColIndex += span;
                    continue;
                }

                var (insetLeft, insetRight) = SideInsets(padding, borders);
                var budget = Math.Max(0f, available - (float) padding.Vertical - horizontalEdges);
                var paragraphTops = isFirstFragment ? new List<float>() : null;
                var (content, continuation, height) = LayoutCellFragment(
                    cell,
                    boxX + insetLeft,
                    rowY + (float) padding.Top + topEdge,
                    cellWidth - insetLeft - insetRight,
                    budget,
                    cell.Properties.VerticalAlignment,
                    start.Value,
                    budget,
                    row,
                    boxX + cellWidth,
                    paragraphTops);

                continuations[cellIndex] = continuation;
                anyContinues |= continuation != null;
                usedHeight = Math.Max(usedHeight, height + (float) padding.Vertical);

                // Cell-anchored behind-text art belongs to the row's first fragment; repeating it on every
                // continuation would stamp it down the document. One anchored to a paragraph the fragment
                // did not reach stands from the row's top.
                List<PlacedItem> floatShapes = [];
                if (paragraphTops != null)
                {
                    floatShapes = [.. ResolveCellFloats(cell, boxX, cellWidth, available, boxX + insetLeft, rowY + (float) padding.Top + topEdge, paragraphTops, behindText: true)];
                    List<PlacedItem> frontShapes = [.. ResolveCellFloats(cell, boxX, cellWidth, available, boxX + insetLeft, rowY + (float) padding.Top + topEdge, paragraphTops, behindText: false)];
                    if (frontShapes.Count > 0)
                    {
                        content = [.. content, .. frontShapes];
                    }
                }

                cells.Add(new(boxX, rowY, cellWidth, available, cell.Properties.BackgroundColorHex, drawn, content, cell.Properties.ClipOverflow, (float) cell.Properties.ClipSpillLeftPoints, (float) cell.Properties.ClipSpillRightPoints, bottomEdge, cell.Properties.Diagonals, floatShapes));
                dataBars.Add(isFirstFragment ? cell.Properties.DataBar : null);

                cellX += cellWidth;
                gridColIndex += span;
            }

            // Every fragment shrinks to what it actually used, the one that carries on included — Word closes
            // it tight around its content rather than stretching it to the region bottom (_probe_cantsplit_
            // tall_off: Word's closing rule sits at 708.96 against a 720pt content bottom, hard against the
            // 53 lines it holds).
            var fragmentHeight = Math.Min(available, usedHeight + horizontalEdges);

            // A whole row CARRIED TO A REGION TOP keeps its authored atLeast floor (w:trHeight): Word
            // places such a row at its declared height (_probe_trail2_nested/_bordered: a 100pt row of ~25pt
            // content puts the paragraph after the table at 174.72pt, against 99.36 content-sized). Only
            // there: a row squeezed into a page-bottom remainder, or split across regions, fills by content
            // (no probe covers distributing a declared height across fragments).
            if (isFirstFragment &&
                atRegionStart &&
                !anyContinues &&
                !row.IsExactHeight &&
                TableLayout.DeclaredRowHeight(row, table.Properties) is { } declaredFloor)
            {
                fragmentHeight = Math.Min(available, Math.Max(fragmentHeight, declaredFloor));
            }

            var boxed = new List<PlacedCell>(cells.Count);
            for (var index = 0; index < cells.Count; index++)
            {
                var cell = cells[index];
                var content = CutCellPictures(cell.Content, cell.X, cell.Y, cell.Width, fragmentHeight);
                boxed.Add(
                    cell with
                    {
                        Height = fragmentHeight,
                        Content = dataBars[index] is { } bar ? [DataBarShading(bar, cell.X, cell.Y, cell.Width, fragmentHeight), .. content] : content
                    });
            }

            var placed = new PlacedTableRow(tableX, rowY, tableWidth, fragmentHeight, table, rowIndex, false, boxed)
            {
                GridOrigin = FlowOrigin(table, tableX, tableWidth)
            };
            return (placed, continuations, fragmentHeight, usedHeight + horizontalEdges, hosted);
        }

        // A spreadsheet icon set's icon, as Excel draws it in a 16px square at 100%: placed by the cell's
        // alignment when it stands alone (inventory-list-with-highlighting's centred flags), 2px in from
        // the left beside a value. Each is a few polygons on that 16px grid in the colours sampled off
        // the references (inventory-list-with-highlighting's red flag D45431, back-to-school-planner's
        // check 447E6B); a set not drawn here leaves its cell blank where the value is hidden.
        static IEnumerable<PlacedItem> IconItems(CellIcon icon, float x, float y, float width, float height)
        {
            var parts = IconParts(icon.Set, icon.Id);
            if (parts.Count == 0)
            {
                yield break;
            }

            var unit = (float) (0.75 * icon.Scale);
            var size = 16 * unit;
            var left = icon.Alignment switch
            {
                TextAlignment.Center => x + (width - size) / 2,
                TextAlignment.Right => x + width - size - 2 * unit,
                _ => x + 2 * unit
            };
            var top = icon.VerticalAlignment switch
            {
                CellVerticalAlignment.Top => y + unit,
                CellVerticalAlignment.Center => y + (height - size) / 2,
                _ => y + height - size - unit
            };
            foreach (var (color, points) in parts)
            {
                yield return new PlacedShape(left, top, size, size, new()
                {
                    WidthPoints = size,
                    HeightPoints = size,
                    FillColorHex = color,
                    Preset = PresetShape.Rect,
                    Subpaths = [[.. points.Select(_ => (_.X / 16, _.Y / 16))]]
                });
            }
        }

        // An icon's polygons on Excel's 16px grid, each in its colour.
        static List<(string Color, (double X, double Y)[] Points)> IconParts(string set, int id)
        {
            (double X, double Y)[] up = [(8, 1), (14.5, 7.5), (10.5, 7.5), (10.5, 15), (5.5, 15), (5.5, 7.5), (1.5, 7.5)];

            (double X, double Y)[] Turned((double X, double Y)[] points, int quarterTurns) =>
            [
                .. points.Select(_ => quarterTurns switch
                {
                    1 => (16 - _.Y, _.X),
                    2 => (16 - _.X, 16 - _.Y),
                    _ => _
                })
            ];

            var arrow = id switch
            {
                0 => Turned(up, 2),
                1 => Turned(up, 1),
                _ => up
            };
            switch (set)
            {
                case "3Flags":
                case "4Flags":
                    return
                    [
                        ("808080", [(3, 1), (4.5, 1), (4.5, 15), (3, 15)]),
                        (id switch {0 => "D45431", 1 => "FFC000", _ => "4F9A43"}, [(4.5, 1.5), (13, 5), (4.5, 8.5)])
                    ];
                case "3ArrowsGray":
                    return [("808080", arrow)];
                case "3Arrows":
                    return [(id switch {0 => "D45431", 1 => "FFC000", _ => "4F9A43"}, arrow)];
                case "3Symbols2" when id == 2:
                    return [("447E6B", [(0.5, 8.5), (3.25, 5.75), (6.5, 9), (13, 2.5), (15.75, 5.25), (6.5, 14.5)])];
                default:
                    return [];
            }
        }

        // A spreadsheet data bar, under the cell's text. Excel draws it 3px in from the cell's left
        // edge, 2px from its right, 1px under its top and 2px over its bottom, in its own pixels at
        // 100% (to-do-list-for-projects' reference, 96 dpi: a 93px cell of a 41px row holds a bar of
        // 36px whose 90% is 78px), shrunk with the sheet. A merge the page's edge cuts has its bar laid
        // over the whole merge and cut at the cell (CellDataBar.CutBeforePoints).
        static PlacedShading DataBarShading(CellDataBar bar, float x, float y, float width, float height)
        {
            var pixel = (float) (0.75 * bar.InsetScale);
            var mergeX = x - (float) bar.CutBeforePoints;
            var room = Math.Max(0f, width + (float) (bar.CutBeforePoints + bar.CutAfterPoints) - 5 * pixel);
            var left = Math.Max(x, mergeX + 3 * pixel);
            var right = Math.Min(x + width, mergeX + 3 * pixel + room * (float) Math.Clamp(bar.Fraction, 0, 1));
            return new(left, y + pixel, Math.Max(0f, right - left), Math.Max(0f, height - 3 * pixel), bar.ColorHex);
        }

        // Every fragment draws its whole box, split edges included: Word CLOSES the fragment that carries on
        // with a rule at 708.96 and REOPENS the continuation with another at 72.00 (_probe_cantsplit_tall_off).
        // The edges are charged to the fragment's content budget (BuildRowFragment).
        static CellBorders? FragmentBorders(TableCell cell, TableElement table, int rowIndex, int gridColIndex, int colCount, TableRow row) =>
            TableLayout.ResolveCellBorders(cell.Properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);

        // Where a cell's box starts, `cellX` being where its first grid column does counted from the table's
        // left: a right-to-left table counts them from its right.
        static float CellLeft(TableElement table, float tableX, float tableWidth, float cellX, float cellWidth)
        {
            if (table.Properties.IsRightToLeft)
            {
                return tableX + tableWidth - (cellX - tableX) - cellWidth;
            }

            return cellX;
        }

        // The width of the grid columns a row's w:gridBefore leaves empty — where its first cell starts.
        static float LeadingGridWidth(float[] colWidths, int gridBefore)
        {
            var width = 0f;
            for (var column = 0;
                 column < gridBefore &&
                 column < colWidths.Length;
                 column++)
            {
                width += colWidths[column];
            }

            return width;
        }

        // Builds a placed row at the current cursor: the row box plus each cell's box, shading, borders and
        // laid-out content. Merge-continuation cells contribute nothing (the originating cell covers them),
        // and a merge-restart cell's box spans the merged rows' heights. With `merges`, the merged cells are
        // left for the page's end or the merge's to draw (OpenMerge), and the row only takes them in.
        // `tableTop` is where a table laid out whole begins, as a slide's always is: its fills stand by it.
        PlacedTableRow BuildRow(float rowY, TableElement table, int rowIndex, float[] colWidths, float[] rowHeights, int colCount, float tableX, float tableWidth, bool isRepeatedHeader, bool resumeMerges = false, List<OpenMerge>? merges = null, float? tableTop = null)
        {
            List<OpenMerge>? hosted = null;
            var row = table.Rows[rowIndex];
            var rowHeight = rowHeights[rowIndex];
            var cells = new List<PlacedCell>();
            var gaps = new List<PlacedShading>();
            List<PlacedItem>? fills = null;
            if (rowIndex == 0 &&
                table.Properties.Fill is { } ground)
            {
                fills = [.. TableFill(ground, tableX, rowY, tableWidth, rowHeights.Sum(), tableX, rowY)];
            }

            List<(int Index, int GridColumn, float X)>? resumed = null;
            var cellX = tableX + LeadingGridWidth(colWidths, row.GridBefore);
            var gridColIndex = row.GridBefore;
            var detached = table.Properties.CellSpacingPoints > 0;

            // The horizontal edges TableHeightCalculator charged this row: its top edge always (an exact
            // row excepted), its bottom edge only when it closes the table. Word hangs each edge DOWN from
            // its grid line and starts the content under the whole declared stack — a 6pt rule puts the
            // row's text 6pt lower than an unbordered row's, a 3pt `double` 9pt lower (_probe_cellw /
            // _probe_cellfam, XPS) — so the reserve is spent above the content, not left under it.
            var lastRowIndex = table.Rows.Count - 1;
            var topEdge = TableHeightCalculator.IsPinnedExact(row) ? 0f : TableHeightCalculator.TopEdgeReserve(table, colCount, rowIndex);
            var bottomEdge = TableHeightCalculator.IsPinnedExact(table.Rows[lastRowIndex]) ? 0f : TableHeightCalculator.HorizontalBorderWidth(table, colCount, lastRowIndex, top: false);

            // Detached-border model: the table FRAME is its own box at the row extent — left/right
            // on every row, top/bottom closing the first/last — with each cell's box inset inside
            // its slot (TableLayout.CellSpacingInsets carries the Word-probed gap law). A synthetic
            // content-less cell carries the frame so the painters need no new item kind.
            if (detached &&
                TableLayout.Frame(table.Properties) is {HasAnyBorder: true} frame)
            {
                var frameEdges = new CellBorders
                {
                    Top = rowIndex == 0 ? frame.Top : BorderEdge.None,
                    Bottom = rowIndex == table.Rows.Count - 1 ? frame.Bottom : BorderEdge.None,
                    Left = frame.Left,
                    Right = frame.Right
                };
                cells.Add(new(tableX, rowY, tableWidth, rowHeight, null, frameEdges, [], BottomEdgeInset: rowIndex == lastRowIndex ? bottomEdge : 0f));
            }

            for (var cellIndex = 0; cellIndex < row.Cells.Count && gridColIndex < colCount; cellIndex++)
            {
                var cell = row.Cells[cellIndex];
                var span = cell.Properties.GridSpan;

                var cellWidth = 0f;
                for (var offset = 0; offset < span && gridColIndex + offset < colCount; offset++)
                {
                    cellWidth += colWidths[gridColIndex + offset];
                }

                var slotX = CellLeft(table, tableX, tableWidth, cellX, cellWidth);
                if (merges != null &&
                    MergeAt(merges, table, cell, rowIndex, gridColIndex) is var (spanned, merge) &&
                    spanned)
                {
                    if (merge is {Host: null})
                    {
                        merge.From = rowIndex;
                        merge.X = slotX;
                        merge.Top = rowY;
                        merge.Width = cellWidth;
                        merge.CellIndex = cells.Count;
                        (hosted ??= []).Add(merge);
                    }

                    cellX += cellWidth;
                    gridColIndex += span;
                    continue;
                }

                if (cell.Properties.VerticalMerge == VerticalMergeType.Continue)
                {
                    if (resumeMerges)
                    {
                        (resumed ??= []).Add((cells.Count, gridColIndex, slotX));
                    }

                    cellX += cellWidth;
                    gridColIndex += span;
                    continue;
                }

                var cellHeight = cell.Properties.VerticalMerge == VerticalMergeType.Restart
                    ? TableLayout.CalculateVerticalMergeHeight(table, rowIndex, gridColIndex, rowHeights)
                    : rowHeight;
                var endRowIndex = cell.Properties.VerticalMerge == VerticalMergeType.Restart
                    ? TableLayout.VerticalMergeEndRow(table, rowIndex, gridColIndex)
                    : rowIndex;
                var cellBottomEdge = endRowIndex == lastRowIndex ? bottomEdge : 0f;
                if (cell.Properties.GapColorHex is { } gapColor)
                {
                    gaps.Add(new(slotX, rowY, cellWidth, cellHeight, gapColor));
                }

                var boxX = slotX;
                var boxY = rowY;
                var boxWidth = cellWidth;
                var boxHeight = cellHeight;
                if (detached)
                {
                    var insets = TableLayout.CellSpacingInsets(table.Properties, gridColIndex, span, colCount, rowIndex, table.Rows.Count);
                    boxX += (float) insets.Left;
                    boxY += (float) insets.Top;
                    boxWidth -= (float) insets.Horizontal;
                    boxHeight -= (float) insets.Vertical;
                }

                if (cell.Properties.Fill is { } fill)
                {
                    fills ??= [];
                    fills.AddRange(TableFill(fill, boxX, boxY, boxWidth, boxHeight, tableX, tableTop ?? rowY));
                }

                var padding = endRowIndex > rowIndex
                    ? TableLayout.MergePadding(cell.Properties, table.Properties, row, table.Rows[endRowIndex])
                    : TableLayout.GetEffectivePadding(cell.Properties, table.Properties, row);
                var borders = TableLayout.ResolveCellBorders(cell.Properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);
                var (insetLeft, insetRight) = SideInsets(padding, borders);
                var paragraphTops = new List<float>();
                var content = cell.Properties.TextDirection == CellTextDirection.LeftToRight
                    ? LayoutCellContent(cell, boxX + insetLeft, boxY + (float) padding.Top + topEdge, boxWidth - insetLeft - insetRight, boxHeight - (float) padding.Vertical - topEdge - cellBottomEdge, cell.Properties.VerticalAlignment, row, boxX + boxWidth, paragraphTops)
                    : LayoutRotatedCellContent(cell, boxX + insetLeft, boxY + (float) padding.Top + topEdge, boxWidth - insetLeft - insetRight, boxHeight - (float) padding.Vertical - topEdge - cellBottomEdge);

                content = CutCellPictures(content, boxX, boxY, boxWidth, boxHeight);

                // Behind-text floats (a label template's coloured cell background and freeform blobs) paint
                // before the cell's paragraphs, and outside any clip (PlacedCell.Floats); in-front ones
                // join the content after the paragraphs, so they paint over the text.
                List<PlacedItem> floatShapes = [.. ResolveCellFloats(cell, boxX, boxWidth, boxHeight, boxX + insetLeft, boxY + (float) padding.Top + topEdge, paragraphTops, behindText: true)];
                List<PlacedItem> frontShapes = [.. ResolveCellFloats(cell, boxX, boxWidth, boxHeight, boxX + insetLeft, boxY + (float) padding.Top + topEdge, paragraphTops, behindText: false)];
                if (frontShapes.Count > 0)
                {
                    content = [.. content, .. frontShapes];
                }

                // A cell's content is cut at its sides (labels/15's swash "f", PlacedCell), and a
                // w:hRule="exact" row clips what its cells cannot hold below too — Word's reference for
                // table_layout_tall_row shows two of the company cell's three lines in its 80pt row, the
                // third hidden. Any other row grows to its content, so nothing runs out of its foot —
                // except a rotated cell, whose text asks nothing of the row (MeasureVerticalCellHeight)
                // and is cut at the box: _probe_rotated's 72pt "Header" alone in its row shows only the
                // part of the "H" inside the row.
                var clipVertically = cell.Properties.ClipOverflow || row.IsExactHeight || cell.Properties.TextDirection != CellTextDirection.LeftToRight;

                // A vertical merge takes its top from the head, its bottom from its LAST cell and each
                // row's stretch of its sides from that row's cell (TableLayout.MergeSegmentBorders).
                // Sides that agree down the span stay one box, so its corners join as any cell's do;
                // sides that differ are drawn as a content-less box per row, after the merged cell so
                // its shading stays underneath.
                var drawnBorders = TableLayout.DrawnCellBorders(cell.Properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);
                CellBorders[]? sideSegments = null;
                if (endRowIndex > rowIndex)
                {
                    var segments = TableLayout.MergeSegmentBorders(table, rowIndex, endRowIndex, gridColIndex, colCount);
                    if (detached ||
                        segments.All(_ => _.Left == segments[0].Left &&
                                          _.Right == segments[0].Right))
                    {
                        drawnBorders =
                            segments[0] with
                            {
                                Bottom = segments[^1].Bottom
                            };
                    }
                    else
                    {
                        drawnBorders = null;
                        sideSegments = segments;
                    }
                }

                if (cell.Properties.DataBar is { } dataBar)
                {
                    content = [DataBarShading(dataBar, boxX, boxY, boxWidth, boxHeight), .. content];
                }

                if (cell.Properties.Icon is { } icon)
                {
                    content = [.. IconItems(icon, boxX, boxY, boxWidth, boxHeight), .. content];
                }

                cells.Add(new(boxX, boxY, boxWidth, boxHeight, cell.Properties.BackgroundColorHex, drawnBorders, content, true, (float) cell.Properties.ClipSpillLeftPoints, (float) cell.Properties.ClipSpillRightPoints, cellBottomEdge, cell.Properties.Diagonals, floatShapes, ClipVertically: clipVertically));

                if (sideSegments != null)
                {
                    var segmentY = rowY;
                    for (var segment = 0; segment < sideSegments.Length; segment++)
                    {
                        var segmentHeight = rowHeights[rowIndex + segment];
                        var isLast = segment == sideSegments.Length - 1;
                        cells.Add(new(slotX, segmentY, cellWidth, segmentHeight, null, sideSegments[segment], [], BottomEdgeInset: isLast ? cellBottomEdge : 0f));
                        segmentY += segmentHeight;
                    }
                }

                cellX += cellWidth;
                gridColIndex += span;
            }

            if (resumed != null)
            {
                ResumeMerges(cells, resumed, rowY, table, rowIndex, colWidths, rowHeights, colCount, tableX, tableWidth);
            }

            var placed = new PlacedTableRow(tableX, rowY, tableWidth, rowHeight, table, rowIndex, isRepeatedHeader, cells)
            {
                Gaps = gaps,
                GridOrigin = FlowOrigin(table, tableX, tableWidth),
                Fills = fills ?? []
            };
            if (hosted != null)
            {
                foreach (var merge in hosted)
                {
                    merge.Host = placed;
                    if (!merges!.Contains(merge))
                    {
                        merges.Add(merge);
                    }
                }
            }

            return placed;
        }

        // The vertical merge a cell of a table placed row by row belongs to: the one it opens, or the one it
        // continues. Not Spanned is a cell to be drawn as any other — one in no merge, or heading one that
        // no row continues. A continuation with nothing above it to continue is spanned by no merge at all,
        // and draws nothing.
        static (bool Spanned, OpenMerge? Merge) MergeAt(List<OpenMerge> merges, TableElement table, TableCell cell, int rowIndex, int gridColumn)
        {
            switch (cell.Properties.VerticalMerge)
            {
                case VerticalMergeType.Continue:
                    return (true, merges.Find(_ => _.GridColumn == gridColumn));
                case VerticalMergeType.Restart:
                    // A split row comes back to the merge it opened with each fragment.
                    if (merges.Find(_ => _.GridColumn == gridColumn) is { } opened)
                    {
                        return (true, opened);
                    }

                    var last = TableLayout.VerticalMergeEndRow(table, rowIndex, gridColumn);
                    return last == rowIndex ? (false, null) : (true, new(cell, rowIndex, last, gridColumn));
                default:
                    return (false, null);
            }
        }

        // The part of a merge that stands on one page, from the row it opened in there down to row `to`,
        // whose foot is at `foot`, with `footEdge` of that kept for the rule that closes it. What Word
        // draws, probed (_probe_merge1-4):
        //   - the merged cell's own shading, and the edges the rows of the part declare: its top is the
        //     first one's top edge and its bottom the last one's bottom edge, so a part is closed at
        //     the page's foot, and reopened, as the rows beside it are;
        //   - `cut`, as many of the text's lines as the part holds, and the rest overleaf. A nested table
        //     is cut between its rows. A page whose part is too short for even the next line shows none;
        //   - text aligned to the centre or the foot in the merge's first part is so within that part, even
        //     where it runs on; the parts after it are all set from the top;
        //   - rotated text whole in the first part, wrapped to that part's height, and none after.
        // Foot is how far down the text and its margins reach.
        (List<PlacedCell> Cells, CellSplitPoint? Continuation, float Foot) BuildMergePart(OpenMerge merge, TableElement table, float[] colWidths, float[] rowHeights, int colCount, int to, float foot, float footEdge, bool cut)
        {
            var cell = merge.Cell;
            var properties = cell.Properties;
            var head = table.Rows[merge.Head];
            var opens = !merge.IsCarriedOn;
            var (padding, topEdge, insetLeft, insetRight, gaps) = MergePartInsets(merge, table, colCount, to);

            var boxX = merge.X + (float) gaps.Left;
            var boxY = merge.Top + (float) gaps.Top;
            var boxWidth = merge.Width - (float) gaps.Horizontal;
            var whole = opens && !cut && rowHeights.Length > 0;
            var boxHeight = (whole ? TableLayout.CalculateVerticalMergeHeight(table, merge.Head, merge.GridColumn, rowHeights) : foot - merge.Top) - (float) gaps.Vertical;
            var textX = boxX + insetLeft;
            var textY = boxY + (float) padding.Top + topEdge;
            var textWidth = boxWidth - insetLeft - insetRight;
            var textHeight = boxHeight - (float) padding.Vertical - topEdge - footEdge;

            IReadOnlyList<PlacedItem> content = [];
            CellSplitPoint? continuation = null;
            var usedHeight = 0f;
            var paragraphTops = opens ? new List<float>() : null;
            if (properties.TextDirection != CellTextDirection.LeftToRight)
            {
                if (opens)
                {
                    content = LayoutRotatedCellContent(cell, textX, textY, textWidth, textHeight);
                }
            }
            else if (merge.Start is { } start)
            {
                // A part that is this row's alone has to take something, or a line taller than any page would
                // be put off for ever. The tolerance is for the rounding of a foot summed row by row.
                (content, continuation, usedHeight) = LayoutCellFragment(
                    cell,
                    textX,
                    textY,
                    textWidth,
                    textHeight,
                    opens ? properties.VerticalAlignment : CellVerticalAlignment.Top,
                    start,
                    cut ? Math.Max(0f, textHeight) + 0.01f : null,
                    head,
                    boxX + boxWidth,
                    paragraphTops,
                    mergePart: true,
                    mayBeEmpty: merge.From < merge.Last);
            }

            content = CutCellPictures(content, boxX, boxY, boxWidth, boxHeight);

            // The merge's anchored drawings go with its first part, as a split row's go with its first
            // fragment.
            List<PlacedItem> floatShapes = [];
            if (paragraphTops != null)
            {
                floatShapes = ResolveCellFloats(cell, boxX, boxWidth, boxHeight, textX, textY, paragraphTops, behindText: true);
                var frontShapes = ResolveCellFloats(cell, boxX, boxWidth, boxHeight, textX, textY, paragraphTops, behindText: false);
                if (frontShapes.Count > 0)
                {
                    content = [.. content, .. frontShapes];
                }
            }

            // One box where its rows agree on its sides, else a content-less box per row, as in BuildRow.
            var segments = TableLayout.MergeSegmentBorders(table, merge.From, to, merge.GridColumn, colCount);
            var together = table.Properties.CellSpacingPoints > 0 ||
                           segments.All(_ => _.Left == segments[0].Left &&
                                             _.Right == segments[0].Right);
            var borders = together
                ? segments[0] with
                {
                    Bottom = segments[^1].Bottom
                }
                : null;

            // An exact last row does not grow for the text (_probe_merge4: eleven lines down six exact 30pt
            // rows, broken after the third, end at the foot of the sixth), so it is cut there.
            var clipVertically = properties.ClipOverflow ||
                                 head.IsExactHeight ||
                                 !cut && table.Rows[merge.Last].IsExactHeight ||
                                 properties.TextDirection != CellTextDirection.LeftToRight;
            List<PlacedCell> cells = [new(boxX, boxY, boxWidth, boxHeight, properties.BackgroundColorHex, borders, content, true, (float) properties.ClipSpillLeftPoints, (float) properties.ClipSpillRightPoints, footEdge, properties.Diagonals, floatShapes, ClipVertically: clipVertically)];
            if (!together &&
                rowHeights.Length > 0)
            {
                var segmentY = merge.Top;
                for (var segment = 0; segment < segments.Length; segment++)
                {
                    var isLast = segment == segments.Length - 1;
                    var segmentHeight = isLast && !whole ? foot - segmentY : rowHeights[merge.From + segment];
                    cells.Add(new(merge.X, segmentY, merge.Width, segmentHeight, null, segments[segment], [], BottomEdgeInset: isLast ? footEdge : 0f));
                    segmentY += segmentHeight;
                }
            }

            return (cells, continuation, textY + usedHeight + (float) (padding.Bottom + gaps.Bottom) + footEdge);
        }

        // What stands between the box of a merge's part and its text, the part running from the row it opens
        // in on this page to row `to`: the margins of those two rows, the edge above the first, and the gaps
        // of a table whose cells stand apart.
        static (CellSpacing Padding, float TopEdge, float Left, float Right, CellSpacing Gaps) MergePartInsets(OpenMerge merge, TableElement table, int colCount, int to)
        {
            var properties = merge.Cell.Properties;
            var head = table.Rows[merge.Head];
            var first = table.Rows[merge.From];
            var padding = TableLayout.MergePadding(properties, table.Properties, head, first, table.Rows[to]);
            var topEdge = TableHeightCalculator.IsPinnedExact(first) ? 0f : TableHeightCalculator.TopEdgeReserve(table, colCount, merge.From);
            var borders = TableLayout.ResolveCellBorders(properties, table.Properties, merge.Head, merge.GridColumn, table.Rows.Count, colCount, head, table.Rows);
            var (left, right) = SideInsets(padding, borders);
            var gaps = table.Properties.CellSpacingPoints > 0
                ? TableLayout.CellSpacingInsets(table.Properties, merge.GridColumn, properties.GridSpan, colCount, merge.From, table.Rows.Count)
                : new(0);
            return (padding, topEdge, left, right, gaps);
        }

        // Draws the merges that end in the row just placed, whose foot is at `foot`. A fragment closed by its
        // own rule says how much of its height that rule is (`closingEdge`); any other row reserves its
        // bottom edge only where it closes the table.
        void CloseMerges(TableElement table, List<OpenMerge>? merges, float[] colWidths, float[] rowHeights, int colCount, int rowIndex, float foot, float? closingEdge = null)
        {
            if (merges == null)
            {
                return;
            }

            for (var index = 0; index < merges.Count; index++)
            {
                var merge = merges[index];
                if (merge.Last != rowIndex)
                {
                    continue;
                }

                var row = table.Rows[rowIndex];
                var footEdge = closingEdge ??
                               (rowIndex < table.Rows.Count - 1 || TableHeightCalculator.IsPinnedExact(row)
                                   ? 0f
                                   : TableHeightCalculator.HorizontalBorderWidth(table, colCount, rowIndex, top: false));
                StandInHost(merges, merge, BuildMergePart(merge, table, colWidths, rowHeights, colCount, rowIndex, foot, footEdge, cut: false).Cells, foot);
                merges.RemoveAt(index);
                index--;
            }
        }

        // Cuts every merge still open at a page break: what its rows down to `rowIndex` hold of it is drawn on
        // this page, and it carries on from there in the first of its rows overleaf.
        void CutMerges(TableElement table, List<OpenMerge>? merges, float[] colWidths, float[] rowHeights, int colCount, int rowIndex, float foot, float footEdge)
        {
            if (merges == null)
            {
                return;
            }

            foreach (var merge in merges)
            {
                if (merge.Host == null)
                {
                    continue;
                }

                var (cells, continuation, _) = BuildMergePart(merge, table, colWidths, rowHeights, colCount, rowIndex, foot, footEdge, cut: true);
                StandInHost(merges, merge, cells, foot);
                merge.Start = continuation;
                merge.Host = null;
                merge.IsCarriedOn = true;
            }
        }

        // Puts a merge's part among the cells of the row it opened in, where its own cell belongs, with what
        // shows round it down to the part's foot.
        void StandInHost(List<OpenMerge> merges, OpenMerge merge, List<PlacedCell> cells, float foot)
        {
            var host = merge.Host;
            var index = items.Count - 1;
            while (!ReferenceEquals(items[index], host))
            {
                index--;
            }

            var filled = host with
            {
                Cells = [.. host.Cells.Take(merge.CellIndex), .. cells, .. host.Cells.Skip(merge.CellIndex)]
            };
            if (merge.Cell.Properties.GapColorHex is { } gapColor)
            {
                filled = filled with
                {
                    Gaps = [.. filled.Gaps, new(merge.X, merge.Top, merge.Width, foot - merge.Top, gapColor)]
                };
            }

            items[index] = filled;
            foreach (var other in merges)
            {
                if (!ReferenceEquals(other.Host, host))
                {
                    continue;
                }

                other.Host = filled;
                if (other.GridColumn > merge.GridColumn)
                {
                    other.CellIndex += cells.Count;
                }
            }
        }

        // How far the last row of a merge grows for its text depends on how much of the text the pages before
        // have taken, which is only ever whole lines: Word-probed (_probe_merge2), nine 20pt lines merged
        // down six 30pt rows fill the 180pt exactly on one page, but broken after the third row they leave
        // 10pt of it empty, and the last row grows by the 10pt the other five then lack. So once a page has
        // broken a merge, the rows from the next one on are sized again: only a row that ends a merge can
        // have grown, and each is taken back to its own height and grown for what is left.
        void RegrowRows(TableElement table, List<OpenMerge> merges, float[] colWidths, float[] rowHeights, int colCount, int nextRow)
        {
            var reach = nextRow - 1;
            var affected = new List<OpenMerge>();
            foreach (var merge in merges)
            {
                affected.Add(merge);
                reach = Math.Max(reach, merge.Last);
            }

            // A merge that starts beside one of those, and ends in or past the same rows, is sized on them.
            for (var rowIndex = nextRow; rowIndex <= reach; rowIndex++)
            {
                var row = table.Rows[rowIndex];
                var gridColumn = row.GridBefore;
                foreach (var cell in row.Cells)
                {
                    if (gridColumn >= colCount)
                    {
                        break;
                    }

                    if (cell.Properties.VerticalMerge == VerticalMergeType.Restart)
                    {
                        var last = TableLayout.VerticalMergeEndRow(table, rowIndex, gridColumn);
                        affected.Add(new(cell, rowIndex, last, gridColumn)
                        {
                            Width = colWidths.Skip(gridColumn).Take(cell.Properties.GridSpan).Sum()
                        });
                        reach = Math.Max(reach, last);
                    }

                    gridColumn += cell.Properties.GridSpan;
                }
            }

            foreach (var last in affected.Select(_ => _.Last).Distinct())
            {
                rowHeights[last] = OwnRowHeight(table, last, colWidths, colCount);
            }

            foreach (var merge in affected)
            {
                var last = table.Rows[merge.Last];
                if (merge.Start == null ||
                    TableHeightCalculator.IsPinnedExact(last))
                {
                    continue;
                }

                // The rows the part has: those placed since it opened on this page, then those to come.
                var begun = merge.Head < nextRow;
                var room = 0f;
                if (begun)
                {
                    if (merge.Host == null)
                    {
                        merge.From = nextRow;
                    }
                    else
                    {
                        room = y - merge.Top;
                    }
                }

                for (var rowIndex = begun ? nextRow : merge.Head; rowIndex <= merge.Last; rowIndex++)
                {
                    room += rowHeights[rowIndex];
                }

                float needed;
                if (!merge.IsCarriedOn)
                {
                    needed = TableHeightCalculator.MeasureCellHeight(merge.Cell, merge.Width, table.Properties, measurer, table.Rows[merge.Head], last);
                    if (!TableHeightCalculator.IsPinnedExact(table.Rows[merge.Head]))
                    {
                        needed += TableHeightCalculator.TopEdgeReserve(table, colCount, merge.Head);
                    }
                }
                else
                {
                    var (padding, topEdge, insetLeft, insetRight, gaps) = MergePartInsets(merge, table, colCount, merge.Last);
                    var (_, _, textHeight) = LayoutCellFragment(merge.Cell, 0, 0, merge.Width - (float) gaps.Horizontal - insetLeft - insetRight, 0, CellVerticalAlignment.Top, merge.Start.Value, null, table.Rows[merge.Head], mergePart: true);
                    needed = textHeight + topEdge + (float) (padding.Vertical + gaps.Vertical);
                }

                if (merge.Last == table.Rows.Count - 1)
                {
                    needed += TableHeightCalculator.HorizontalBorderWidth(table, colCount, merge.Last, top: false);
                }

                if (needed > room)
                {
                    rowHeights[merge.Last] += needed - room;
                }
            }
        }

        // A sheet's merge that a page break parts is printed by Excel on both pages, each cut at the rows
        // its page holds: weekly-lesson-planner's five-row "FRI" label keeps its text centred on all five
        // rows on the first page, cut at the page's last row, and prints its last two rows overleaf as the
        // label's fill alone. The page breaking off cuts what the rows above it placed (CutAtFoot); the
        // first row overleaf resumes each merge it continues here, as the merge's head would draw it from
        // above the page, cut at the row's top. Neither part draws the edge at the cut.
        void ResumeMerges(List<PlacedCell> cells, List<(int Index, int GridColumn, float X)> resumed, float rowY, TableElement table, int rowIndex, float[] colWidths, float[] rowHeights, int colCount, float tableX, float tableWidth)
        {
            var heads = new Dictionary<int, PlacedTableRow>();
            for (var index = resumed.Count - 1; index >= 0; index--)
            {
                var (insertAt, gridColumn, x) = resumed[index];
                var head = TableLayout.VerticalMergeStartRow(table, rowIndex, gridColumn);
                if (!heads.TryGetValue(head, out var headRow))
                {
                    var above = 0f;
                    for (var aboveIndex = head; aboveIndex < rowIndex; aboveIndex++)
                    {
                        above += rowHeights[aboveIndex];
                    }

                    headRow = BuildRow(rowY - above, table, head, colWidths, rowHeights, colCount, tableX, tableWidth, false);
                    heads[head] = headRow;
                }

                var parts = headRow.Cells
                    .Where(_ => Math.Abs(_.X - x) < 0.01f &&
                                _.Y + _.Height > rowY + 0.01f)
                    .Select(_ => CutCell(_, Math.Max(_.Y, rowY), _.Y + _.Height));
                cells.InsertRange(insertAt, parts);
            }
        }

        // A break between a table's rows, above row `nextRow`: the merges it parts are cut at the page's foot
        // first, a sheet's by Excel's rule.
        void BreakTable(TableElement table, List<OpenMerge>? merges, float[] colWidths, float[] rowHeights, int colCount, int nextRow)
        {
            if (table.Properties.IsSheetGrid)
            {
                CutAtFoot(table);
            }

            CutMerges(table, merges, colWidths, rowHeights, colCount, nextRow - 1, y, footEdge: 0f);
            AdvanceColumnOrPage();
        }

        // A sheet's rows on the page a break ends: every cell running past the last row's foot (a merge
        // the break parts) is cut there (ResumeMerges carries the rest overleaf), and a merge's side
        // segment wholly under it is dropped.
        void CutAtFoot(TableElement table)
        {
            var foot = y;
            for (var index = 0; index < items.Count; index++)
            {
                if (items[index] is not PlacedTableRow {IsRepeatedHeader: false} placed ||
                    !ReferenceEquals(placed.Table, table) ||
                    placed.Cells.All(_ => _.Y + _.Height <= foot + 0.01f))
                {
                    continue;
                }

                var cells = placed.Cells
                    .Where(_ => _.Y < foot - 0.01f)
                    .Select(_ => _.Y + _.Height > foot + 0.01f ? CutCell(_, _.Y, foot) : _)
                    .ToList();
                items[index] = placed with
                {
                    Cells = cells
                };
            }
        }

        // The part of a cell between top and bottom: its content where it stood, clipped to the part, and
        // no edge drawn where it was cut.
        static PlacedCell CutCell(PlacedCell cell, float top, float bottom)
        {
            var cutAbove = top > cell.Y + 0.01f;
            var cutBelow = bottom < cell.Y + cell.Height - 0.01f;
            return cell with
            {
                Y = top,
                Height = bottom - top,
                Borders = cell.Borders is { } borders
                    ? borders with
                    {
                        Top = cutAbove ? BorderEdge.None : borders.Top,
                        Bottom = cutBelow ? BorderEdge.None : borders.Bottom
                    }
                    : null,
                BottomEdgeInset = cutBelow ? 0 : cell.BottomEdgeInset,
                ClipContent = true,
                ClipVertically = true
            };
        }

        // Word insets a cell's content by the LARGER of its margin and half its border stack on each side —
        // the same max the autofit measure charges (TableLayout.HalfBorder carries the probe) — so a wide
        // rule with a small margin pushes the text in, and the default 5.4pt margin swallows any rule
        // under 10.8pt.
        static (float Left, float Right) SideInsets(CellSpacing padding, CellBorders? borders) =>
            ((float) Math.Max(padding.Left, TableLayout.HalfBorder(borders?.Left)),
                (float) Math.Max(padding.Right, TableLayout.HalfBorder(borders?.Right)));

        // A picture in a line of a cell is cut at the cell's box on every side, turned or not, with the line round
        // it and its shadow, whatever spacing its paragraph has (Word 16, 2026-12-28, compatibility modes 12 and
        // 15, merged and nested cells too), and any other drawing at the cell's right edge. Word-probed
        // (_probe_widepic): a picture declared 300pt wide in a fixed 200pt cell is drawn at its own scale
        // from the cell's left content edge and ends at the cell's border, in a one-cell table and in the
        // first of two cells alike (nothing of it shows in the cell beside it), with 20pt cell margins as
        // with the default ones (the cut is at the border, past the right margin), and right-aligned as
        // left-aligned. An autofit table grows its column to the picture instead, and a body paragraph
        // lets a 600pt picture run to the page's edge. A shape, a text box and a group are cut there too
        // (2026-12-24: 200pt of each in a 120pt cell drew 120).
        static IReadOnlyList<PlacedItem> CutCellPictures(IReadOnlyList<PlacedItem> content, float cellX, float cellY, float cellWidth, float cellHeight)
        {
            var cellRight = cellX + cellWidth;
            content = CutPictures(content, cellX, cellY, cellRight, cellY + cellHeight);
            List<PlacedItem>? cut = null;
            for (var index = 0; index < content.Count; index++)
            {
                if (content[index] is not PlacedLine {Images.Count: > 0} line)
                {
                    continue;
                }

                PlacedImage[]? images = null;
                for (var imageIndex = 0; imageIndex < line.Images.Count; imageIndex++)
                {
                    var image = line.Images[imageIndex];
                    if (image.Reach != null ||
                        image.X + image.Width - cellRight <= 0.5f ||
                        image.X >= cellRight)
                    {
                        continue;
                    }

                    // On its other sides a line's width or a turn can take it out of its box
                    var beyond = image.Width + image.Height;
                    images ??= [.. line.Images];
                    images[imageIndex] = Shown(image, image.X - beyond, image.Y - beyond, cellRight, image.Y + image.Height + beyond);
                }

                if (images != null)
                {
                    cut ??= [.. content];
                    cut[index] = line with
                    {
                        Images = images
                    };
                }
            }

            return cut ?? content;
        }

        // A cell's shapes, pictures, text boxes and floating WordArt (TableCell.Floats) and its charts (which the
        // parser leaves in the cell's content), placed where Word puts a drawing anchored in a cell. Word-
        // probed (_probe_cellfloat, Word 16, compatibility mode 15, 2026-12-17: a table indented 72pt,
        // its second cell's box at 288.3 with 36pt left padding, 36pt pictures anchored to its second
        // paragraph): every anchor resolves against the cell, layoutInCell="0" alike —
        //   horizontally, from the page   → the cell's box left (page 18 drew at 306.5);
        //                 anything else → the cell's text left, inside its padding (margin, column and
        //                                 character 18 all drew at 342.3);
        //   vertically,   page or margin → the cell's text top, inside its top border and padding (89.5;
        //                                  page 500 drew at 589.5, margin 300 at 389.5; a 6pt top border
        //                                  moved both 5.5pt down, as it moved the text, and 24pt top
        //                                  padding 24pt more, _probe_cellfloat2/3);
        //                 paragraph or line → the anchor paragraph's top before its spacing (106.4, the
        //                                     foot of the line above a 48pt-before paragraph; 12 drew at
        //                                     118.4 for both).
        // Nothing is held inside the cell: menus/06's orange bar, anchored 736pt above its cell's paragraph,
        // is off the page in Word, where the deleted renderers' clamp to the cell's top edge (learned on
        // brochures/07's balloons, which no longer reach a cell's floats) drew it across the head of page 2.
        // A percentage offset is taken of the cell's box, which is unprobed. Behind-text ones paint with the
        // cell's floats, outside its clip; in-front ones join its content, and are cut at its sides as
        // in-front shapes are, where Word lets them overhang.
        List<PlacedItem> ResolveCellFloats(TableCell cell, float boxLeft, float boxWidth, float boxHeight, float textLeft, float textTop, IReadOnlyList<float> paragraphTops, bool behindText)
        {
            var items = new List<PlacedItem>();

            (float X, float Y) Position(HorizontalAnchor horizontal, double horizontalOffset, double? horizontalPercent, VerticalAnchor vertical, double verticalOffset, double? verticalPercent, int ordinal, DocumentElement element)
            {
                var x = horizontal == HorizontalAnchor.Page ? boxLeft : textLeft;
                x += horizontalPercent is { } across ? (float) (across * boxWidth) : (float) horizontalOffset;
                var y = vertical is VerticalAnchor.Page or VerticalAnchor.Margin || ordinal >= paragraphTops.Count
                    ? textTop
                    : paragraphTops[ordinal];
                y += verticalPercent is { } down ? (float) (down * boxHeight) : (float) verticalOffset;
                var (groupX, groupY) = GroupShift(element);
                return (x + groupX, y + groupY);
            }

            for (var index = 0; index < cell.Floats.Count; index++)
            {
                var ordinal = index < cell.FloatAnchorParagraphOrdinals.Count ? cell.FloatAnchorParagraphOrdinals[index] : 0;
                switch (cell.Floats[index])
                {
                    // Solid, gradient, outline and image fills, an image-fill shape as a plain image as for
                    // body floats (brochures/04's construction photo).
                    case FloatingShapeElement shape when shape.BehindText == behindText:
                    {
                        var (x, y) = Position(shape.HorizontalAnchor, shape.HorizontalPositionPoints, shape.HorizontalPositionPercent, shape.VerticalAnchor, shape.VerticalPositionPoints, shape.VerticalPositionPercent, ordinal, shape);
                        items.AddRange(ShapeItems(shape, x, y));
                        break;
                    }

                    case FloatingImageElement image when image.BehindText == behindText && IsDrawable(image):
                    {
                        var (x, y) = Position(image.HorizontalAnchor, image.HorizontalPositionPoints, image.HorizontalPositionPercent, image.VerticalAnchor, image.VerticalPositionPoints, image.VerticalPositionPercent, ordinal, image);
                        items.AddRange(PlaceImageItems(image, x, y));
                        break;
                    }

                    case FloatingTextBoxElement declaredBox when declaredBox.BehindText == behindText:
                    {
                        var textBox = TextBoxSize.Of(declaredBox, measurer);
                        var (x, y) = Position(textBox.HorizontalAnchor, textBox.HorizontalPositionPoints, textBox.HorizontalPositionPercent, textBox.VerticalAnchor, textBox.VerticalPositionPoints, textBox.VerticalPositionPercent, ordinal, textBox);
                        items.AddRange(TextBoxItems(textBox, x, y));
                        break;
                    }

                    case FloatingWordArtElement wordArt when wordArt.BehindText == behindText:
                    {
                        var (x, y) = Position(wordArt.HorizontalAnchor, wordArt.HorizontalPositionPoints, wordArt.HorizontalPositionPercent, wordArt.VerticalAnchor, wordArt.VerticalPositionPoints, wordArt.VerticalPositionPercent, ordinal, wordArt);
                        items.AddRange(FloatingWordArtItems(wordArt, x, y));
                        break;
                    }
                }
            }

            // A chart stays in the cell's content, ahead of the paragraph it is anchored to, and is drawn
            // in front of the text.
            if (!behindText)
            {
                var paragraphs = 0;
                foreach (var element in cell.Content)
                {
                    if (element is ParagraphElement)
                    {
                        paragraphs++;
                    }
                    else if (element is FloatingChartElement chart)
                    {
                        var (x, y) = Position(chart.HorizontalAnchor, chart.HorizontalPositionPoints, null, chart.VerticalAnchor, chart.VerticalPositionPoints, null, paragraphs, chart);
                        items.AddRange(ChartItems(chart, x, y));
                    }
                }
            }

            return items;
        }

        // Lays out a nested table (a table inside a cell) at a fixed position with no page breaks: its
        // columns fit the cell width, its row heights come from the shared calculator (which already
        // measures nested tables when sizing the outer cell), and each row is built at the running Y.
        // Returns the placed rows and the table's total height.
        // `origin` is what the table was placed against (PlacedTableRow.GridOrigin), `left` when left out.
        (IReadOnlyList<PlacedItem> Items, float Height) LayoutNestedTable(TableElement table, float left, float top, float width, float? origin = null, bool inCell = false)
        {
            var colCount = TableLayout.GetColumnCount(table);
            if (colCount == 0 || table.Rows.Count == 0)
            {
                return ([], 0f);
            }

            var (colWidths, rowHeights) = TableGeometry(table, colCount, width);

            var tableWidth = 0f;
            foreach (var colWidth in colWidths)
            {
                tableWidth += colWidth;
            }

            var rows = new List<PlacedItem>();
            var rowY = top;
            for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                var row = BuildRow(rowY, table, rowIndex, colWidths, rowHeights, colCount, left, tableWidth, false, tableTop: top);
                rows.Add(row with
                {
                    GridOrigin = origin ?? left,
                    InCell = inCell
                });
                rowY += rowHeights[rowIndex];
            }

            return (rows, rowY - top);
        }

        // Where a nested table stands in the cell's text width: by its w:jc as one on the page does
        // (ComputeTableX), else as far in as its w:tblInd. Word-probed 2026-12-24 on tables of its own HTML
        // import: centred and right ones stand there, and a 60pt indent sets one 60pt in. One that hangs into
        // the margin on the page does not hang out of the cell: its frame stands where the cell's text does.
        float NestedTableLeft(TableElement table, float left, float width)
        {
            var properties = table.Properties;
            var fromLeft = properties.Alignment is not (TextAlignment.Center or TextAlignment.Right);

            // As far in as its indent and half its rule (TableShifts.InCell).
            var inset = (float) Math.Max(properties.IndentPoints, properties.Shifts.InCell);
            if (fromLeft &&
                !properties.IsRightToLeft)
            {
                return left + inset;
            }

            var colCount = TableLayout.GetColumnCount(table);
            if (colCount == 0 || table.Rows.Count == 0)
            {
                return left;
            }

            var tableWidth = TableGeometry(table, colCount, width).ColWidths.Sum();
            var slack = width - tableWidth;
            var tableX = properties.Alignment switch
            {
                _ when fromLeft => left + inset,
                TextAlignment.Center => left + slack / 2,
                _ => left + slack + (properties.IsRightToLeft ? 0 : (float) properties.Shifts.RightAligned)
            };
            return FromItsStart(table, tableX, tableWidth, left, width);
        }

        // Where a table stands that would stand at `tableX` were its columns to run from the left: a
        // right-to-left one is placed so from the right of its room.
        static float FromItsStart(TableElement table, float tableX, float tableWidth, float areaLeft, float areaWidth)
        {
            if (table.Properties.IsRightToLeft)
            {
                return areaLeft + areaWidth - (tableX - areaLeft) - tableWidth;
            }

            return tableX;
        }

        // Where a header's or a footer's table stands, by its indent alone.
        float BandTableLeft(TableElement table, float left, float width)
        {
            var tableX = left + (float) (table.Properties.IndentPoints + table.Properties.Shifts.Indented);
            var colCount = TableLayout.GetColumnCount(table);
            if (!table.Properties.IsRightToLeft ||
                colCount == 0 ||
                table.Rows.Count == 0)
            {
                return tableX;
            }

            return FromItsStart(table, tableX, TableGeometry(table, colCount, width).ColWidths.Sum(), left, width);
        }

        // The rows of a nested table from `from` on that fit above `limit`, for a cell that breaks across
        // pages: LayoutNestedTable's, stopping before the first row that does not and handing back its
        // index. A row that continues a merge of the nested table's own is not parted from the row above.
        // At least one row is taken unless the caller has somewhere better for it (`mayBeEmpty`).
        (IReadOnlyList<PlacedItem> Items, float Height, int? NextRow) LayoutNestedRows(TableElement table, float left, float top, float width, int from, float limit, bool mayBeEmpty, float origin)
        {
            var colCount = TableLayout.GetColumnCount(table);
            if (colCount == 0 || table.Rows.Count == 0)
            {
                return ([], 0f, null);
            }

            var (colWidths, rowHeights) = TableGeometry(table, colCount, width);
            var tableWidth = colWidths.Sum();
            var rows = new List<PlacedItem>();
            var rowY = top;
            for (var rowIndex = from; rowIndex < table.Rows.Count; rowIndex++)
            {
                if ((rows.Count > 0 || mayBeEmpty) &&
                    !IsMergeContinuation(table.Rows[rowIndex]))
                {
                    var foot = rowY + rowHeights[rowIndex];
                    for (var tied = rowIndex + 1; tied < table.Rows.Count && IsMergeContinuation(table.Rows[tied]); tied++)
                    {
                        foot += rowHeights[tied];
                    }

                    if (foot > limit)
                    {
                        return (rows, rowY - top, rowIndex);
                    }
                }

                var row = BuildRow(rowY, table, rowIndex, colWidths, rowHeights, colCount, left, tableWidth, false);
                rows.Add(row with
                {
                    GridOrigin = origin,
                    InCell = true
                });
                rowY += rowHeights[rowIndex];
            }

            return (rows, rowY - top, null);
        }

        // A table's column widths and row heights at one measure. Both derive only from the table, that
        // width and the measurer, and every caller treats them as read-only, so they are computed once per
        // (table, width) and shared: a header or footer table is measured to reserve its band and laid out
        // again (LayoutNestedTable) on every page, and a floating table is sized and then laid out. A
        // measurer that outlives the layout keeps them (MeasureMemory), for a page field's second pass and
        // for the next edit.
        readonly Dictionary<(TableElement Table, float Width), (float[] ColWidths, float[] RowHeights)> tableGeometryCache = measurer.TableGeometries ?? [];

        (float[] ColWidths, float[] RowHeights) TableGeometry(TableElement table, int colCount, float width)
        {
            foreach (var _ in TableGeometrySteps(table, colCount, width))
            {
            }

            return tableGeometryCache[(table, width)];
        }

        // TableGeometry as steps, one after each row measured, for its columns' widths (which only a table
        // that fits its columns to their content measures for) and then for its own height; none for a
        // table already measured.
        IEnumerable<int> TableGeometrySteps(TableElement table, int colCount, float width)
        {
            if (tableGeometryCache.ContainsKey((table, width)))
            {
                yield break;
            }

            var colWidths = new float[colCount];
            foreach (var row in TableLayout.ColumnWidthSteps(table, colCount, width, measurer, colWidths))
            {
                yield return row;
            }

            var rowHeights = new float[table.Rows.Count];
            foreach (var row in TableHeightCalculator.RowHeightSteps(table, colWidths, measurer, rowHeights, addInteriorBorders: true))
            {
                yield return row;
            }

            tableGeometryCache[(table, width)] = (colWidths, rowHeights);
        }

        // The total height a table would occupy at the given width — the sum of its row heights. Used to
        // anchor a footer band (whose bottom sits a fixed distance above the page edge) before laying it out,
        // and to reserve a header table's height above the body (HeaderReservedTop).
        float NestedTableHeight(TableElement table, float width)
        {
            var colCount = TableLayout.GetColumnCount(table);
            if (colCount == 0 || table.Rows.Count == 0)
            {
                return 0f;
            }

            var (_, rowHeights) = TableGeometry(table, colCount, width);
            var total = 0f;
            foreach (var rowHeight in rowHeights)
            {
                total += rowHeight;
            }

            return total;
        }

        // Stacks a cell's paragraphs from the top of its padded interior, wrapping each to the cell width,
        // then shifts them down for centre/bottom vertical alignment within the available height. No page
        // breaks — the row height already accommodates the content. A nested table lays out inline too.
        // A w:textDirection cell (btLr / tbRl): the content wraps against the cell's HEIGHT and stacks
        // across its width — laid out in an unrotated box of those swapped dimensions centred on the
        // content box, then rotated into place by the painters (PlacedRotatedGroup). btLr reads bottom to
        // top (−90°), tbRl top to bottom (+90°). Word wraps "Header" in feature_capture/01's 75pt-wide
        // header cell into two vertical lines against the row's height.
        IReadOnlyList<PlacedItem> LayoutRotatedCellContent(TableCell cell, float contentLeft, float contentTop, float contentWidth, float contentHeight)
        {
            var centreX = contentLeft + contentWidth / 2;
            var centreY = contentTop + contentHeight / 2;
            var unrotatedLeft = centreX - contentHeight / 2;
            var unrotatedTop = centreY - contentWidth / 2;
            var items = LayoutCellContent(cell, unrotatedLeft, unrotatedTop, contentHeight, contentWidth, cell.Properties.VerticalAlignment);
            var rotation = cell.Properties.TextDirection == CellTextDirection.BottomToTop ? -90 : 90;
            return [new PlacedRotatedGroup(unrotatedLeft, unrotatedTop, contentHeight, contentWidth, items, rotation)];
        }

        IReadOnlyList<PlacedItem> LayoutCellContent(TableCell cell, float contentLeft, float contentTop, float contentWidth, float availableHeight, CellVerticalAlignment verticalAlignment, TableRow? row = null, float? cellRight = null, List<float>? paragraphTops = null) =>
            LayoutCellFragment(cell, contentLeft, contentTop, contentWidth, availableHeight, verticalAlignment, default, budget: null, row, cellRight, paragraphTops).Items;

        /// <summary>
        /// Lays a cell's content out from <paramref name="start"/>, stopping once <paramref name="budget"/>
        /// points of height are used. A null budget places everything — the whole-row case. With a budget
        /// the return carries the point the content reached, so
        /// the caller can continue the cell on the next page; <c>null</c> means the cell finished.
        /// At least one line is always placed, so a budget too small to hold anything still advances.
        /// <paramref name="paragraphTops"/>, when given to a fragment from the cell's start, is filled with
        /// the top of each <see cref="ParagraphElement"/> of the cell's content before its spacing, in
        /// order — what a drawing anchored to it is measured from (<see cref="ResolveCellFloats"/>).
        /// <paramref name="mergePart"/> is a page's part of a vertical merge (<see cref="BuildMergePart"/>)
        /// rather than a split row's fragment: it is aligned within its box even where the content runs on,
        /// a nested table in it breaks between its rows, a split point's line then counting those, and
        /// where it <paramref name="mayBeEmpty"/> it takes no line that does not fit.
        /// </summary>
        (IReadOnlyList<PlacedItem> Items, CellSplitPoint? Continuation, float Height) LayoutCellFragment(
            TableCell cell,
            float contentLeft,
            float contentTop,
            float contentWidth,
            float availableHeight,
            CellVerticalAlignment verticalAlignment,
            CellSplitPoint start,
            float? budget,
            TableRow? row = null,
            float? cellRight = null,
            List<float>? paragraphTops = null,
            bool mergePart = false,
            bool mayBeEmpty = false)
        {
            var lines = new List<PlacedItem>();
            var cellY = contentTop;
            var lastCellAfter = 0f;
            var lastCellContextual = false;
            var lastCellIsParagraph = false;
            string? lastCellStyleId = null;
            var bodyEndTrim = 0f;
            // A continuation fragment is never at the cell's start, so its first paragraph does not get the
            // first-paragraph spacing-before treatment (and a paragraph resumed mid-way gets no spacing at all).
            var first = start is {ElementIndex: 0, LineIndex: 0};
            var limit = budget is { } allowed ? contentTop + allowed : float.MaxValue;
            CellSplitPoint? continuation = null;

            // The floating tables the cell's text wraps round (CellFloatWrap), once one is reached.
            CellFloatWrap? floatWrap = null;

            // Paragraph-border run (w:pBdr) within the cell — the same group law the page flow applies
            // through SharesBorderGroupWith: consecutive same-bordered paragraphs share ONE box, stroked
            // when the run ends, with w:between ruling the internal boundaries (cover-letters/10's date
            // cell: three Heading2 paragraphs whose STYLE carries a top rule draw one rule above the first).
            // TableHeightCalculator.MeasureCellHeight charges the same reserves so measure = placement.
            ParagraphProperties? cellBorderRun = null;
            var cellBorderRunItemsIndex = 0;
            var cellBorderRunTop = 0f;
            var cellBorderRunBottom = 0f;
            List<float>? cellBorderBetweens = null;

            void FlushCellBorderRun()
            {
                if (cellBorderRun is not {Borders: { } runBorders} run)
                {
                    cellBorderRun = null;
                    cellBorderBetweens = null;
                    return;
                }

                var boxLeft = contentLeft + (float) (run.LeftIndentPoints - run.HangingIndentPoints) - (float) run.BorderLeftSpacePoints - borderBoxLeftOutset;
                var boxWidth = contentWidth - (float) run.LeftIndentPoints - (float) run.RightIndentPoints
                               + (float) run.HangingIndentPoints + (float) run.BorderLeftSpacePoints + (float) run.BorderRightSpacePoints
                               + borderBoxLeftOutset + borderBoxRightOutset;
                var boxTop = cellBorderRunTop - (float) run.BorderTopSpacePoints;
                var boxHeight = cellBorderRunBottom - cellBorderRunTop + (float) run.BorderTopSpacePoints + (float) run.BorderBottomSpacePoints;

                // The run's shading fills the whole box, out to the rules, behind its member lines — as
                // FlushBorderRun does in the page flow (brochures/06's QuoteAlt/QuoteSource box, an olive
                // w:shd under white text).
                if (!string.IsNullOrEmpty(run.BackgroundColorHex))
                {
                    lines.Insert(cellBorderRunItemsIndex, new PlacedShading(boxLeft, boxTop, boxWidth, boxHeight, run.BackgroundColorHex));
                }

                lines.Add(new PlacedBorder(boxLeft, boxTop, boxWidth, boxHeight, runBorders));
                if (cellBorderBetweens != null)
                {
                    foreach (var betweenY in cellBorderBetweens)
                    {
                        lines.Add(
                            new PlacedBorder(
                                boxLeft,
                                betweenY,
                                boxWidth,
                                0,
                                new()
                                {
                                    Top = run.BorderBetween
                                }));
                    }

                    cellBorderBetweens = null;
                }

                cellY += EdgeReserve(runBorders.Bottom, run.BorderBottomSpacePoints);
                cellBorderRun = null;
            }

            for (var elementIndex = start.ElementIndex; elementIndex < cell.Content.Count; elementIndex++)
            {
                var element = cell.Content[elementIndex];
                bodyEndTrim = 0;
                // Where a paragraph was cut in half by a page break, resume at the line it reached.
                var resumeLine = elementIndex == start.ElementIndex ? start.LineIndex : 0;

                // Anything already placed and no room left for this element: stop here and let the caller
                // continue the cell on the next page. An end mark that takes no height needs no room.
                if (budget != null &&
                    (lines.Count > 0 || mayBeEmpty) &&
                    cellY >= limit &&
                    !(mergePart && element is ParagraphElement {IsCollapsedCellMark: true}))
                {
                    continuation = new(elementIndex, resumeLine);
                    break;
                }

                // Where a paragraph begins, before its spacing: the foot of what came before it, as a
                // drawing anchored to it in the page flow is measured (_probe_anchor_ref) and in a cell
                // too (_probe_cellfloat: 12pt from a 48pt-before paragraph stands 12pt under the line
                // above it). The parser counts paragraphs alone, as here.
                if (element is ParagraphElement)
                {
                    paragraphTops?.Add(cellY);
                }

                // A floating table in a cell stands at its offset from where it is anchored and takes no
                // place in the cell's flow: the paragraphs either side of it keep their spacing against
                // each other. Anchored to the text, it stands under the previous paragraph's space-after
                // (Word-probed, _probe_cellfloat: 24pt after moves it 24pt down) and the text after it
                // wraps round it (CellFloatWrap): beside it, or under it when there is no room beside.
                // labels/09's ticket numbers are such tables, one in each ticket's left stub,
                // text-anchored a twip in. Anchored to the margin or the page, it stands where that puts it
                // on the page and the text does not move for it.
                if (element is TableElement {Properties.IsFloating: true} floatingTable)
                {
                    var floating = floatingTable.Properties;
                    var floatingWidth = TableLayout.CalculateColumnWidths(floatingTable, TableLayout.GetColumnCount(floatingTable), contentWidth, measurer).Sum();
                    // Anchored to the text or to the margin, a table in a cell is measured from the cell's
                    // text, then pushed left so it ends no further right than the cell does (Word-probed,
                    // a 216pt cell whose text starts at 72.6: offsets of 72pt and 144pt put the nested text
                    // at 145.2 and 216.0, 288pt still at 216.0, and a margin anchor at 72pt at 145.2 too).
                    // agendas-minutes/14's address block is such a table, pushed back to end at its cell's edge.
                    float floatingLeft;
                    if (floating.FloatingHorizontalAnchor == FloatingTableHorizontalAnchor.Page)
                    {
                        floatingLeft = (float) floating.FloatingXOffsetPoints;
                    }
                    else
                    {
                        floatingLeft = contentLeft + (float) floating.FloatingXOffsetPoints;
                        var right = cellRight ?? contentLeft + contentWidth;
                        floatingLeft = Math.Min(floatingLeft, right - floatingWidth);
                    }
                    var floatingTop = floating.FloatingVerticalAnchor switch
                    {
                        FloatingTableVerticalAnchor.Page => (float) floating.FloatingYOffsetPoints,
                        FloatingTableVerticalAnchor.Margin => this.contentTop + (float) floating.FloatingYOffsetPoints,
                        _ => cellY + (first ? 0 : lastCellAfter) + (float) floating.FloatingYOffsetPoints
                    };
                    var (floatingItems, floatingHeight) = LayoutNestedTable(floatingTable, floatingLeft, floatingTop, floatingWidth);
                    lines.AddRange(floatingItems);
                    if (CellFloatWrap.Wraps(floatingTable))
                    {
                        (floatWrap ??= new()).Add(floatingTable, floatingLeft, floatingTop, floatingWidth, floatingHeight);
                    }

                    continue;
                }

                // A nested table lays out at the cell cursor with no page breaks — the outer row height
                // already accommodates it (TableHeightCalculator measures nested tables), and the
                // vertical-alignment shift below moves its rows with the rest of the content.
                if (element is TableElement nestedTable)
                {
                    FlushCellBorderRun();
                    cellY += first ? 0 : lastCellAfter;
                    first = false;
                    if (mergePart)
                    {
                        var (partItems, partHeight, nextRow) = LayoutNestedRows(nestedTable, NestedTableLeft(nestedTable, contentLeft, contentWidth), cellY, contentWidth, resumeLine, limit, mayBeEmpty || lines.Count > 0, contentLeft);
                        lines.AddRange(partItems);
                        cellY += partHeight;
                        if (nextRow is { } nextNestedRow)
                        {
                            continuation = new(elementIndex, nextNestedRow);
                            break;
                        }
                    }
                    else
                    {
                        var (nestedItems, nestedHeight) = LayoutNestedTable(nestedTable, NestedTableLeft(nestedTable, contentLeft, contentWidth), cellY, contentWidth, contentLeft, inCell: true);
                        lines.AddRange(nestedItems);
                        cellY += nestedHeight;
                    }

                    lastCellAfter = 0;
                    lastCellContextual = false;
                    lastCellIsParagraph = false;
                    continue;
                }

                // An unwarped WordArt in a cell (menus/03's EVENT/DATE labels, wedding/08's badge) paints its
                // box chrome and its centred text inside the cell, taking its declared height.
                if (element is WordArtElement cellWordArt)
                {
                    FlushCellBorderRun();

                    // It goes over whole, as a line does.
                    if (mergePart &&
                        (lines.Count > 0 || mayBeEmpty) &&
                        cellY + (first ? 0 : lastCellAfter) + (float) cellWordArt.HeightPoints > limit)
                    {
                        continuation = new(elementIndex, 0);
                        break;
                    }

                    // Its paragraph keeps its spacing, as in the page flow (PlaceWordArt): the larger of the
                    // after before it and its own before, and its own after under it. wedding/08's badge
                    // paragraph keeps its 8pt after, which Word leaves between the badge and the Title
                    // under it, where the two Titles either side of it had closed up.
                    cellY += first ? (float) cellWordArt.SpacingBeforePoints : Math.Max(lastCellAfter, (float) cellWordArt.SpacingBeforePoints);
                    first = false;
                    var wordArtWidth = Math.Min((float) cellWordArt.WidthPoints, contentWidth);

                    // The box stands in the cell where its paragraph's w:jc puts it, as it does in the
                    // page flow (PlaceWordArt): wedding/08's centred ampersand badge.
                    var wordArtLeft = contentLeft + AlignmentOffset(cellWordArt.Alignment, contentWidth, wordArtWidth);
                    lines.AddRange(WordArtItems(cellWordArt, wordArtLeft, cellY, wordArtWidth));
                    cellY += (float) cellWordArt.HeightPoints;
                    lastCellAfter = (float) cellWordArt.SpacingAfterPoints;
                    lastCellContextual = false;
                    lastCellIsParagraph = false;
                    continue;
                }

                // An HTML <hr> in a cell is the page flow's: a 0.75pt gray line at the middle of a 6pt slot
                // across the content. It stands under the space after the paragraph before it, as a nested
                // table does, which TableHeightCalculator charges the same way.
                if (element is HorizontalRuleElement)
                {
                    FlushCellBorderRun();
                    cellY += first ? 0 : lastCellAfter;
                    first = false;
                    lines.Add(
                        new PlacedBorder(
                            contentLeft,
                            cellY + 3,
                            contentWidth,
                            0,
                            new()
                            {
                                Top = new()
                                {
                                    IsVisible = true,
                                    WidthPoints = 0.75,
                                    ColorHex = "A0A0A0"
                                }
                            }));
                    cellY += 6;
                    lastCellAfter = 0;
                    lastCellContextual = false;
                    lastCellIsParagraph = false;
                    lastCellStyleId = null;
                    continue;
                }

                // A content control in a cell (labels/07's [Name] placeholders) renders as its synthetic
                // paragraph — the parser resolved each control's visible text (checkbox glyph, dropdown
                // selection, formatted date, plain text) into that paragraph's runs.
                var paragraph = element as ParagraphElement ?? (element as ContentControlElement)?.CellParagraph;

                // The empty end-of-cell mark after a nested table takes no height and none of its
                // spacing (ParagraphElement.IsCollapsedCellMark carries the probe). It still places a
                // zero-height line, so the paragraph keeps a position on the page.
                if (paragraph is {IsCollapsedCellMark: true})
                {
                    FlushCellBorderRun();
                    lines.Add(new PlacedLine(contentLeft, cellY, 0, 0, cellY, paragraph, 0, [], []));
                    continue;
                }

                if (paragraph is null)
                {
                    // Non-paragraph content separates the paragraphs either side of it, so the next one
                    // is not the contextual neighbour of the last (wedding/08's cell is Title, inline
                    // oval, Title — the drawing keeps the two contextual Titles apart).
                    FlushCellBorderRun();
                    lastCellContextual = false;
                    lastCellIsParagraph = false;
                    lastCellStyleId = null;
                    continue;
                }

                var properties = paragraph.Properties;

                // A paragraph that does not continue the open border run closes it here, before its own
                // spacing is charged — mirroring PlaceParagraph's order in the page flow.
                if (cellBorderRun is { } openCellRun &&
                    !openCellRun.SharesBorderGroupWith(properties))
                {
                    FlushCellBorderRun();
                }

                // Space-before, collapsed with the previous paragraph's after (max, not sum). Unlike page
                // flow, a cell's FIRST paragraph keeps its space-before — TableHeightCalculator sizes the
                // cell with it, so the content is positioned with it too. w:contextualSpacing drops a
                // paragraph's own half of the gap against a same-style neighbour as in the page flow
                // (ParagraphGap; cover-letters/09's Address block of five 42pt-after contextual paragraphs
                // sits tight), and TableHeightCalculator applies the same rule.
                // Where the paragraph's own space-before begins, which a change bar on its first line
                // takes in (ChangeBar). And where the whole space in front of it begins, which goes under
                // a floating table with it (CellFloatWrap).
                var spaceTop = cellY;
                var gapTop = cellY;
                if (first)
                {
                    cellY += (float) properties.SpacingBeforePoints;
                }
                else if (elementIndex == start.ElementIndex)
                {
                    // The top of a cell continued from the page before. A paragraph resumed part-way
                    // through has no spacing left to take. One that STARTS here takes only what its
                    // space-before adds beyond the space-after of the paragraph the page before ended
                    // on (ParagraphGap). Word-probed (_probe_cellcont_*, first baseline overleaf against
                    // 89.5pt with no spacing): 30pt before opens at 118.9 after nothing, 99.7 after 20pt
                    // and 89.5 after 30pt, in modes 12, 14 and 15; a 30pt-before paragraph cut by the
                    // break carries on at 89.5 (business-plans/15's page 17).
                    if (resumeLine == 0)
                    {
                        var ending = elementIndex > 0
                            ? cell.Content[elementIndex - 1] as ParagraphElement ?? (cell.Content[elementIndex - 1] as ContentControlElement)?.CellParagraph
                            : null;
                        cellY += ending == null
                            ? (float) properties.SpacingBeforePoints
                            : ParagraphGap.Between((float) ending.Properties.SpacingAfterPoints, ending.Properties.ContextualSpacing, ParagraphGap.StyleKey(ending.Properties), true, properties).Before;
                    }
                }
                else
                {
                    var (keptAfter, keptBefore) = ParagraphGap.Between(lastCellAfter, lastCellContextual, lastCellStyleId, lastCellIsParagraph, properties);
                    spaceTop = cellY + keptAfter;
                    cellY += keptAfter + keptBefore;
                }

                first = false;

                // Opening a border run reserves its top rule and w:space, exactly as the page flow does
                // after the collapsed spacing-before.
                if (cellBorderRun == null &&
                    properties.Borders is {HasAnyBorder: true} openingBorders)
                {
                    cellY += EdgeReserve(openingBorders.Top, properties.BorderTopSpacePoints);
                }

                // A member continuing the open box under a w:between rule, as in the page flow.
                float? cellBetweenRule = null;
                if (cellBorderRun != null &&
                    properties.BorderBetweenReservePoints > 0)
                {
                    cellBetweenRule = cellY + (float) (properties.BorderBetweenReservePoints - properties.BorderBetweenSpacePoints);
                    cellY += (float) properties.BorderBetweenReservePoints;
                }

                // A single-line cell wraps against an unbounded width — the line simply runs past the
                // cell's edge. ALIGNMENT still uses the cell's real width, so a short line in such a
                // cell centres and right-aligns exactly as it would in any other (AlignmentOffset
                // leaves an over-long line at the left edge).
                var wrapWidth = cell.Properties.SingleLine ? TableHeightCalculator.UnboundedWidth : contentWidth;
                var paragraphLines = measurer.LayoutLineContents(paragraph, wrapWidth);
                var textLeft = contentLeft + (float) properties.LeftIndentPoints;
                var availableWidth = contentWidth - (float) properties.LeftIndentPoints - (float) properties.RightIndentPoints;

                // A paragraph that meets a floating table sets beside it or goes under it, as
                // TableHeightCalculator.MeasureCellHeight sizes the row for. A paragraph resumed part-way
                // through has already been placed.
                if (floatWrap != null &&
                    resumeLine == 0 &&
                    paragraphLines.Count > 0)
                {
                    var (lineTop, stripLeft, stripWidth, constrained) = floatWrap.Place(gapTop, cellY, paragraphLines[0].Height, contentLeft, contentLeft + contentWidth);
                    var moved = lineTop - cellY;
                    spaceTop += moved;
                    cellBetweenRule += moved;
                    cellY = lineTop;
                    if (constrained)
                    {
                        paragraphLines = measurer.LayoutLineContents(paragraph, cell.Properties.SingleLine ? TableHeightCalculator.UnboundedWidth : stripWidth);
                        textLeft = stripLeft + (float) properties.LeftIndentPoints;
                        availableWidth = stripWidth - (float) properties.LeftIndentPoints - (float) properties.RightIndentPoints;
                    }
                }

                // How many of the paragraph's remaining lines this fragment takes. Without a budget that is
                // all of them (the whole-row path). With one, count what fits — always at least
                // one line, so a fragment can never come out empty and loop forever — then apply the same
                // keep-lines and widow/orphan rules PlaceParagraph uses for the page flow, so a paragraph
                // breaks at the same place whether it sits in the flow or inside a splittable row.
                var remaining = paragraphLines.Count - resumeLine;
                var take = remaining;
                if (budget != null)
                {
                    // A cell paragraph must fit WITH its after-spacing: in the flow Word lets a last
                    // line's after-spacing hang past the page bottom, in a cell it does not — XPS-read
                    // on _probe_cellheight2 (89 one-line Normal paragraphs, 8pt after, line 276): the flow
                    // page holds 28 lines and the same cell 27, its 28th line (bottom 719.2 of 720) moved
                    // overleaf with the 8pt it could not fit. Zero after-spacing (_probe_cellheight)
                    // holds 48 in both. The row-height law already sizes an unsplit row with the trailing
                    // after (TableHeightCalculator), so only the split needs the reserve.
                    take = 0;
                    var probeY = cellY;
                    for (var lineIndex = resumeLine; lineIndex < paragraphLines.Count; lineIndex++)
                    {
                        var candidate = paragraphLines[lineIndex];
                        var afterReserve = lineIndex == paragraphLines.Count - 1 ? (float) properties.SpacingAfterPoints : 0f;
                        if ((lines.Count > 0 || take > 0 || mayBeEmpty) &&
                            probeY + candidate.Height + afterReserve > limit)
                        {
                            break;
                        }

                        probeY += candidate.Height;
                        take++;
                    }

                    // Only when a break actually falls here and there is somewhere better to put the
                    // paragraph — with nothing placed yet, moving it on would just empty this fragment.
                    if ((lines.Count > 0 || mayBeEmpty) &&
                        take < remaining)
                    {
                        if (properties.KeepLines)
                        {
                            take = 0;
                        }
                        else if (properties.WidowControl &&
                                 remaining >= 2)
                        {
                            // Widow carry first, then the orphan rule on what it left, as in PlaceParagraph.
                            if (take == remaining - 1)
                            {
                                take = remaining - 2;
                            }

                            if (take == 1)
                            {
                                take = 0;
                            }
                        }
                    }
                }

                var memberTop = cellY;
                var memberItemsStart = lines.Count;
                var drawShift = 0f;
                for (var lineIndex = resumeLine; lineIndex < resumeLine + take; lineIndex++)
                {
                    var line = paragraphLines[lineIndex];
                    var firstLineShift = FirstLineIndentOffset(properties, lineIndex);
                    var (lineLeft, textStart) = LineStart(properties, PlacedAlignment(properties, lineIndex, paragraphLines.Count), textLeft, firstLineShift, availableWidth - firstLineShift, line.Width, cell.Properties.SingleLine);
                    var baseline = cellY + line.Ascent;

                    // Paragraph shading fills the paragraph's box behind each line, as in the page flow.
                    if (!string.IsNullOrEmpty(properties.BackgroundColorHex))
                    {
                        lines.Add(new PlacedShading(textLeft, cellY, availableWidth, line.Height, properties.BackgroundColorHex));
                    }

                    var (drawnY, drawnHeight, drawnBaseline) = DrawnLine(line, cellY, baseline, ref drawShift);
                    var runs = LineRuns(paragraph, line, lineIndex, lineLeft, textStart);
                    var cellLine = new PlacedLine(lineLeft, drawnY, line.Width, drawnHeight, drawnBaseline, paragraph, lineIndex, runs, MapImages(paragraph, line, lineLeft, drawnBaseline))
                    {
                        ChangeBar = ChangeBar(paragraph, lineIndex, paragraphLines.Count, runs, line.Images, drawnY, drawnHeight, spaceTop, properties.SpacingAfterPoints)
                    };
                    lines.Add(cellLine);
                    lines.AddRange(RevisionRules(line, cellLine));
                    cellY += line.Height;
                }

                if (take < remaining)
                {
                    // The rest of this paragraph continues on the next page. Any open run covering the
                    // PREVIOUS paragraphs still strokes (the loop-exit flush); this split paragraph's own
                    // box is dropped, as in the flow.
                    continuation = new(elementIndex, resumeLine + take);
                    break;
                }

                // Fold this whole-placed paragraph into the open border run, or open one. A paragraph
                // resumed mid-way (a continuation fragment) has no single box and ends the run instead.
                if (resumeLine == 0 &&
                    properties.Borders is {HasAnyBorder: true})
                {
                    if (cellBorderRun == null)
                    {
                        cellBorderRun = properties;
                        cellBorderRunItemsIndex = memberItemsStart;
                        cellBorderRunTop = memberTop;
                    }
                    else if (properties.BorderBetween.IsVisible)
                    {
                        (cellBorderBetweens ??= []).Add(cellBetweenRule ?? cellBorderRunBottom + (float) properties.BorderBetweenSpacePoints);
                    }

                    cellBorderRunBottom = cellY;
                }
                else
                {
                    FlushCellBorderRun();
                }

                lastCellAfter = (float) properties.SpacingAfterPoints;
                lastCellContextual = properties.ContextualSpacing;
                lastCellIsParagraph = true;
                lastCellStyleId = ParagraphGap.StyleKey(properties);
                bodyEndTrim = measurer.BodyEndTrim(paragraph, wrapWidth);
            }

            // A run still open at the end of the cell's content strokes here, before the trailing
            // spacing, so the box closes at its last member's bottom.
            FlushCellBorderRun();

            // The trailing after-spacing counts as content space in full, as MeasureCellHeight sizes the
            // row with it (labels/12's bottom-aligned label cells), an empty paragraph's as well as any
            // other's. Word-probed (_probe_cellafter, Word 16, 2026-12-16): in a 200pt bottom-aligned row,
            // text over an empty paragraph with 48pt after stands 13.8 + 48pt above text alone, as text
            // over a paragraph of text with 48pt after does, and half that in a centred row. Excluding an
            // empty one's, as Morph did until then, set business-plans/12's table of contents, which ends
            // on an empty TOC 1 paragraph, 4.4pt low. A fragment that continues overleaf has no trailing
            // paragraph yet, so it charges none.
            if (continuation == null &&
                !ParagraphGap.DropsCellEndAfter(row, cell))
            {
                cellY += lastCellAfter;
            }

            // A slide's text ends at the descent of its last line, as MeasureCellHeight sizes a row for it.
            if (continuation == null)
            {
                cellY -= bodyEndTrim;
            }

            // The content reaches the foot of every floating table the text wraps round, whatever stands
            // beside it, as the row is sized (CellFloatWrap).
            if (continuation == null &&
                floatWrap != null)
            {
                cellY = Math.Max(cellY, floatWrap.Extent);
            }

            // Centre/bottom alignment shifts the whole content down within the cell's available height
            // (top alignment leaves it at the padded top). A nested table moves with it: Word centres
            // _probe_cellheights' 30.6pt nested table in a 60pt centred row 14.7pt down, and resumes/06's
            // skill bars sit mid-row. Skipped for a split row — its content no longer has one box to be
            // centred in, and Word tops each fragment out — but not for a merge's part, which has a box of
            // its own (BuildMergePart).
            // A spreadsheet cell (ClipOverflow) centres or bottoms text taller than its row as well, the
            // overhang cut at both edges: modern-basic-black-yellow-standard's 60pt INVOICE in a 55pt
            // centred row stands as high as Excel prints it, where topping it out put it 9pt low and
            // cut its foot.
            var overhangs = cell.Properties.ClipOverflow;
            var offset = budget != null && !mergePart
                ? 0f
                : verticalAlignment switch
                {
                    CellVerticalAlignment.Center => (availableHeight - (cellY - contentTop)) / 2,
                    CellVerticalAlignment.Bottom => availableHeight - (cellY - contentTop),
                    _ => 0f
                };
            if (!overhangs)
            {
                offset = Math.Max(0f, offset);
            }

            if (Math.Abs(offset) > 0.01f)
            {
                for (var lineIndex = 0; lineIndex < lines.Count; lineIndex++)
                {
                    lines[lineIndex] = ShiftDown(lines[lineIndex], offset);
                }

                if (paragraphTops != null)
                {
                    for (var index = 0; index < paragraphTops.Count; index++)
                    {
                        paragraphTops[index] += offset;
                    }
                }
            }

            return (lines, continuation, cellY - contentTop);
        }

        // Moves anything a cell's flow placed down by an offset, for cell vertical alignment (ShiftItem).
        static PlacedItem ShiftDown(PlacedItem item, float offset) =>
            ShiftItem(item, offset);

        // Shifts a placed line and everything it carries — its runs and inline images — by (dx, dy). Moving a
        // line into another column (dx) when balancing and dropping it for cell vertical alignment (dy only)
        // both go through here.
        static PlacedLine ShiftLine(PlacedLine line, float dx, float dy)
        {
            var runs = new PlacedRun[line.Runs.Count];
            for (var runIndex = 0; runIndex < line.Runs.Count; runIndex++)
            {
                runs[runIndex] = line.Runs[runIndex] with
                {
                    X = line.Runs[runIndex].X + dx
                };
            }

            var images = line.Images;
            if (images.Count > 0)
            {
                var shifted = new PlacedImage[images.Count];
                for (var imageIndex = 0; imageIndex < images.Count; imageIndex++)
                {
                    shifted[imageIndex] = images[imageIndex] with
                    {
                        X = images[imageIndex].X + dx,
                        Y = images[imageIndex].Y + dy,
                        Composed = images[imageIndex].Composed?.Select(_ => ShiftItem(_, dx, dy)).ToList()
                    };
                }

                images = shifted;
            }

            return line with
            {
                X = line.X + dx,
                Y = line.Y + dy,
                Baseline = line.Baseline + dy,
                Runs = runs,
                Images = images
            };
        }

        // Lays out a header or footer's content as a self-contained band from (left, top), wrapping each
        // paragraph to the band width — no page breaks (a band fits its margin area). Neighbouring
        // paragraphs share their spacing as the body's do (ParagraphGap). Word-probed 2026-12-24 (three
        // paragraphs spaced 0/10, 30/20 and 5/0pt, three at 25/25, contextual ones of one style, and
        // paragraphs either side of a table, each in a header and in a footer). Reuses the body's line mapping, alignment and shading; a band table lays out
        // inline via the nested-table layout, and page-number fields are substituted per page before the
        // band lays out (SubstitutePageFields). Band paragraph borders are a later slice; an empty
        // paragraph adds only its invisible mark line.
        // Each paragraph's pre-spacing top goes into paragraphTops, under the paragraph as parsed, for the band
        // floats anchored to it (ResolveBandImages).
        //
        // A text frame in a band stands as one in the body does (PlaceFrame), the margins it may be anchored to
        // being the body's, and the band's text goes round it. It adds nothing to the band's height. Word-probed
        // 2026-12-25: a page-number frame at the right margin of a footer (w:hAnchor="margin" w:xAlign="right"
        // w:y="1") stood on the footer's own line, and a five-line one in a header left the body where a one-line
        // header leaves it.
        //
        // The band's text goes round the drawings anchored in it as well. `forBody` collects both for the body's
        // text, which goes round them too (AddBandObstacles).
        (List<PlacedItem> Items, float Height) LayoutBand(IReadOnlyList<DocumentElement> elements, float top, PageSettings settings, bool isOddPage, Dictionary<ParagraphElement, float>? paragraphTops = null, WrapObstacles? forBody = null)
        {
            var left = (float) settings.MarginLeft;
            var width = BandWidth(settings);
            var result = new List<PlacedItem>();
            var bandY = top;
            var above = default(SpaceAbove);
            WrapObstacles? around = null;
            for (var index = 0; index < elements.Count; index++)
            {
                var element = elements[index];
                if (element is PositionedFrameElement frame)
                {
                    var next = NextFlowParagraph(elements, index);
                    var textTop = bandY + (next == null ? above.After : above.Between(next.Properties).After);
                    var area = new FrameArea(settings, left, width, (float) settings.MarginTop, (float) (settings.HeightPoints - settings.MarginBottom), isOddPage);
                    var (frameWidth, frameHeight) = FrameSize(frame, width);
                    var frameLeft = area.Left(frame.Frame, frameWidth);
                    var frameTop = area.Top(frame.Frame, frameHeight, textTop);
                    var tops = new List<float>();
                    result.AddRange(FrameItems(frame, frameLeft, frameTop, frameWidth, frameHeight, tops));
                    if (paragraphTops != null)
                    {
                        foreach (var (framed, framedTop) in frame.Content.OfType<ParagraphElement>().Zip(tops))
                        {
                            paragraphTops[framed.Parsed] = framedTop;
                        }
                    }

                    AddFrame(around ??= new(), frame, frameLeft, frameTop, frameWidth, frameHeight);
                    if (forBody != null)
                    {
                        AddFrame(forBody, frame, frameLeft, frameTop, frameWidth, frameHeight);
                    }

                    continue;
                }

                // A header/footer table (a page-number bar, an agenda's footer grid) lays out inline in the
                // band, reusing the nested-table layout.
                //
                // w:tblInd applies here as it does in the body. A band table is the usual way to draw a
                // FULL-BLEED rule or colour bar, and it does that with a NEGATIVE indent: a one-column
                // 12792-twip table indented -1593 starts 79.65pt left of a 36pt margin, i.e. off the paper,
                // and runs the full width of the sheet.
                if (element is TableElement bandTable)
                {
                    bandY += above.BeforeTable(bandTable);
                    above = default;
                    var (tableItems, tableHeight) = LayoutNestedTable(bandTable, BandTableLeft(bandTable, left, width), bandY, width, left);
                    result.AddRange(tableItems);
                    bandY += tableHeight;
                    continue;
                }

                // An inline text box or WordArt, on the line its paragraph gives it. Word-probed (2026-12-24, a
                // 200x40pt box alone in a header's paragraph): it pushed the body down as a line of its height does.
                if (element is WordArtElement wordArt)
                {
                    var host = WordArtParagraph(wordArt);
                    var (after, before) = above.Between(host);
                    above = SpaceAbove.Paragraph(host);
                    var (lineHeight, boxTop) = WordArtLine(wordArt);
                    var boxWidth = (float) wordArt.WidthPoints;
                    bandY += after + before;
                    result.AddRange(WordArtItems(wordArt, left + AlignmentOffset(wordArt.Alignment, width, boxWidth), bandY + boxTop, boxWidth));
                    bandY += lineHeight;
                    continue;
                }

                if (element is not ParagraphElement paragraph)
                {
                    continue;
                }

                var properties = paragraph.Properties;
                var (keptAfter, keptBefore) = above.Between(properties);
                above = SpaceAbove.Paragraph(properties);
                var spaceTop = bandY + keptAfter;
                paragraphTops?[paragraph.Parsed] = spaceTop;
                bandY = spaceTop + keptBefore;
                foreach (var wrap in Wraps(paragraph))
                {
                    var (wrapLeft, wrapTop) = BandPosition(
                        settings,
                        (0, (float) settings.MarginTop),
                        ((float) (settings.HeightPoints - settings.MarginBottom), (float) settings.HeightPoints),
                        wrap.HorizontalAnchor,
                        wrap.HorizontalPositionPoints,
                        wrap.HorizontalPositionPercent,
                        wrap.VerticalAnchor,
                        wrap.VerticalPositionPoints,
                        wrap.VerticalPositionPercent,
                        wrap.VerticalStrip,
                        spaceTop);
                    (around ??= new()).Add(wrap, wrapLeft, wrapTop);
                    forBody?.Add(wrap, wrapLeft, wrapTop);
                }

                var rows = new ParagraphRows(measurer, paragraph, width, around);
                rows.Start(0, left, bandY, keptBefore);
                var firstItem = result.Count;
                var availableWidth = width - (float) properties.LeftIndentPoints - (float) properties.RightIndentPoints;
                var indentLeft = left + (float) properties.LeftIndentPoints;
                var drawShift = 0f;
                for (var rowIndex = 0; rows.Has(rowIndex); rowIndex++)
                {
                    bandY += rows.Above(rowIndex);
                    var stretches = rows.Stretches(rowIndex);
                    var parts = stretches?.Count ?? 1;
                    var rowShift = drawShift;
                    for (var part = 0; part < parts; part++)
                    {
                        var line = stretches?[part].Line ?? rows.Line(rowIndex);
                        var number = rows.Number(rowIndex) + part;
                        var lineCount = part == parts - 1 && !rows.Has(rowIndex + 1) ? number + 1 : int.MaxValue;
                        var firstLineShift = FirstLineIndentOffset(properties, number);
                        var (lineLeft, textStart) = stretches is { } beside
                            ? LineStart(properties, beside[part], isLast: lineCount != int.MaxValue)
                            : LineStart(properties, PlacedAlignment(properties, number, lineCount), indentLeft, firstLineShift, availableWidth - firstLineShift, line.Width);
                        if (!string.IsNullOrEmpty(properties.BackgroundColorHex))
                        {
                            result.Add(Shading(properties.BackgroundColorHex, stretches?[part], indentLeft, bandY, availableWidth, line.Height));
                        }

                        drawShift = rowShift;
                        var (drawnY, drawnHeight, drawnBaseline) = DrawnLine(line, bandY, bandY + line.Ascent, ref drawShift);
                        var runs = LineRuns(paragraph, line, number, lineLeft, textStart, stretches?[part].MarkerX);
                        var bandLine = new PlacedLine(lineLeft, drawnY, line.Width, drawnHeight, drawnBaseline, paragraph, number, runs, MapImages(paragraph, line, lineLeft, drawnBaseline))
                        {
                            ChangeBar = ChangeBar(paragraph, number, lineCount, runs, line.Images, drawnY, drawnHeight, spaceTop, properties.SpacingAfterPoints)
                        };
                        result.Add(bandLine);
                        result.AddRange(RevisionRules(line, bandLine));
                    }

                    bandY += rows.Line(rowIndex).Height;
                }

                CutParagraphPictures(result, firstItem, paragraph, spaceTop, bandY + (float) properties.SpacingAfterPoints);
            }

            return (result, bandY + above.After - top);
        }

        // What a page's PAGE / NUMPAGES / SECTIONPAGES fields read: the displayed number (a section's
        // w:pgNumType/@w:start restarts it on the section's first page, else it runs on — a filler counts
        // a number silently), the document total, and the pages of the page's section (fillers excluded).
        // _probe_sect_b: v, vi, vii | filler | 1, 2, 3 | 4, 5 with NUMPAGES 9 and SECTIONPAGES 3 / 3 / 2.
        // The restart and the chapter are those of the section the page started in (pageStarted), as the
        // header and footer they are read in are; a body field reads its chapter where it stands
        // (BodyPageFieldTexts). A continuous section's restart numbers the page after the one it began on
        // (pageRestartAfter, _probe_contrestart: 1 | 21 | 22 | 41 for restarts of 20 and 40 begun on
        // pages 1 and 3).
        public readonly record struct PageNumbering(int Displayed, int Total, int SectionPages, string? Chapter = null, string ChapterSeparator = "-")
        {
            // What a PAGE field reads: the displayed number in `format`, led by the chapter when the
            // section numbers by chapter (PageSettings.ChapterStyle).
            public string PageText(string? format)
            {
                if (Chapter == null)
                {
                    return PageNumberFormatting.Format(Displayed, format);
                }

                return Chapter + ChapterSeparator + PageNumberFormatting.Format(Displayed, format);
            }
        }

        // Read off the pages' sections and restarts alone, so a flow that let its pages go
        // (OnPageReady, CountPast) numbers them all, but for the chapter a page's PAGE field leads with,
        // which the headings on the pages give (ChapterOn).
        public PageNumbering[] PageNumbers()
        {
            var displayed = new int[bodies.Count];
            var sectionOf = new int[bodies.Count];
            var sectionPages = new List<int>();
            var number = 0;
            for (var index = 0; index < bodies.Count; index++)
            {
                var body = bodies[index];
                if (index == 0 || body.SectionFirst)
                {
                    sectionPages.Add(0);
                }

                number = DisplayedNumber(index, body, number);
                displayed[index] = number;
                sectionOf[index] = sectionPages.Count - 1;
                if (!body.Filler)
                {
                    sectionPages[^1]++;
                }

                if (body.RestartAfter is { } restart)
                {
                    number = restart;
                }
            }

            var result = new PageNumbering[bodies.Count];
            for (var index = 0; index < bodies.Count; index++)
            {
                var started = bodies[index].Started;
                result[index] = new(displayed[index], bodies.Count, sectionPages[sectionOf[index]], ChapterOn(index, started.ChapterStyle), started.ChapterSeparator);
            }

            return result;
        }

        // The number a page shows, counted on from `before`: what the page before it showed, or the
        // restart a continuous section begun on that page carried (PageBody.RestartAfter), 0 before
        // the first page. The first page of the document or of a section starts from its section's
        // w:pgNumType/@w:start where it has one.
        static int DisplayedNumber(int index, PageBody body, int before)
        {
            if ((index == 0 || body.SectionFirst) &&
                body.Started.PageNumberStart is { } start)
            {
                return start;
            }

            return before + 1;
        }

        // The chapter a header's or footer's PAGE field reads on a page: the number of the last
        // chapter heading on or before the page's end, or of the first in the document while none
        // has been reached (PageSettings.ChapterStyle). Null when the section numbers no chapters, or
        // the document has no numbered heading at that level.
        string? ChapterOn(int pageIndex, int? level)
        {
            if (level is not { } chapterLevel)
            {
                return null;
            }

            var headings = ChapterHeadings(bodies.Select(_ => _.Items), chapterLevel);
            if (headings.Count == 0)
            {
                return null;
            }

            var last = headings.LastOrDefault(_ => _.Page <= pageIndex);
            return last.Number ?? headings[0].Number;
        }

        // The header's text band for one page, at the header distance across the full content width. A
        // section's first page takes the first-page header when the section has one (a "different first
        // page" title header, which may be empty); an even page its even variant when the document opts
        // in; other pages the default.
        IReadOnlyList<PlacedItem> HeaderBand(int pageNumber, bool sectionFirst, PageNumbering numbering, PageSettings settings, Dictionary<ParagraphElement, float> paragraphTops)
        {
            var content = SelectVariant(settings, sectionFirst, pageNumber, isHeader: true);
            if (content == null)
            {
                return [];
            }

            return LayoutBand(SubstitutePageFields(content.Elements, numbering, settings.PageNumberFormat), (float) settings.HeaderDistance, settings, pageNumber % 2 == 1, paragraphTops).Items;
        }

        // Picks the header or footer for a page from its section's set: the section's first page takes
        // the first-page variant when the section sets w:titlePg (which may be null — Word shows none on
        // a title page, so no fall-back to the default); an even-numbered page takes the even variant
        // when the document sets w:evenAndOddHeaders — or nothing, when the section has no even part
        // (_probe_sect_b's even pages carry no footer where only a default footer exists); every other
        // page the default. Parity is the physical page's: a numbering restart that would break it gets
        // a filler page first (ApplySectionBreak), so the two never disagree.
        HeaderFooterContent? SelectVariant(PageSettings settings, bool sectionFirst, int pageNumber, bool isHeader)
        {
            var bands = Bands(settings);
            if (sectionFirst &&
                settings.DifferentFirstPage)
            {
                if (isHeader)
                {
                    return bands.FirstPageHeader;
                }

                return bands.FirstPageFooter;
            }

            if (pageNumber % 2 == 0 &&
                bands.EvenAndOddHeaders)
            {
                if (isHeader)
                {
                    return bands.EvenPageHeader;
                }

                return bands.EvenPageFooter;
            }

            if (isHeader)
            {
                return bands.Header;
            }

            return bands.Footer;
        }

        // The footer's text band for one page, anchored so its bottom sits the footer distance above the
        // page's bottom edge, with PAGE/NUMPAGES fields resolved for this page (the bands assemble in a
        // post-pass once the total is known). Page 1 takes the first-page footer when present (often empty —
        // Word shows no footer on a title page); an even page its even variant when the document opts in.
        // 3-way footer tab alignment is a later slice.
        IReadOnlyList<PlacedItem> FooterBand(int pageNumber, bool sectionFirst, PageNumbering numbering, PageSettings settings, Dictionary<ParagraphElement, float> paragraphTops, out float footerTop)
        {
            var content = SelectVariant(settings, sectionFirst, pageNumber, isHeader: false);
            footerTop = (float) (settings.HeightPoints - settings.FooterDistance);
            if (content == null)
            {
                return [];
            }

            var elements = SubstitutePageFields(content.Elements, numbering, settings.PageNumberFormat);
            footerTop = (float) settings.HeightPoints - (float) settings.FooterDistance - BandHeight(elements, settings, isFooter: true);
            return LayoutBand(elements, footerTop, settings, pageNumber % 2 == 1, paragraphTops).Items;
        }

        // Replaces each page-field run's cached text with this page's displayed number (PAGE, in the
        // field's own \* switch format or else the section's w:pgNumType/@w:fmt), the document total
        // (NUMPAGES) or the section's pages (SECTIONPAGES), cloning only the paragraphs that carry a
        // field. A "Page N of M" footer reads correctly across sections. A field inside a band TABLE is
        // substituted too (business-plans/10's footer table). Only a table that holds a field is rebuilt, so the others keep their identity (and with it the
        // geometry cache, TableGeometry).
        static IReadOnlyList<DocumentElement> SubstitutePageFields(IReadOnlyList<DocumentElement> elements, PageNumbering numbering, string? sectionFormat) =>
            MapPageFields(elements, _ => _.WithText(FieldText(_, numbering, sectionFormat)));

        // What a page field reads on a page numbered `numbering`. A PAGEREF reads its bookmark's page,
        // which only the body knows (BodyPageFieldTexts); elsewhere it keeps its cached result.
        static string FieldText(Run field, PageNumbering numbering, string? sectionFormat) =>
            field.PageField switch
            {
                PageFieldKind.PageReference => field.Text,
                PageFieldKind.NumberOfPages => PageNumberFormatting.Format(numbering.Total, field.PageFieldNumberFormat),
                PageFieldKind.SectionPages => PageNumberFormatting.Format(numbering.SectionPages, field.PageFieldNumberFormat),
                _ => numbering.PageText(field.PageFieldNumberFormat ?? sectionFormat)
            };

        // What each page field in the body reads where this layout put it: the number of the page its
        // paragraph starts on, led by the chapter of the last chapter heading before the paragraph, or
        // of the first in the document while none has come (PageSettings.ChapterStyle). Word-probed
        // (_probe_chapter, 2026-11-01): a field before a page's new chapter heading reads the previous
        // chapter and one after it the new one, on the same page.
        //
        // A PAGEREF reads the page its bookmark's paragraph starts on, with that place's chapter, as a
        // PAGE field there would: _probe_pageref's reference to a chapter heading on page 2 printed
        // "2-2" where Word had cached "99". A table of contents is made of them, so its numbers follow
        // the layout. A bookmark the layout did not place leaves the field as Word cached it.
        //
        // A field in a text box reads the page its box is on, the box's text being read after the page's
        // own. Word-probed (2026-12-24): boxes on their own and grouped, in a table's cell, inline and
        // warped, DrawingML's and VML's, each printed its page's number where Word had cached 9.
        public Dictionary<Run, string> BodyPageFieldTexts(IReadOnlyList<DocumentElement> elements, IReadOnlyList<Bookmark>? bookmarks)
        {
            var numbering = PageNumbers();
            var texts = new Dictionary<Run, string>(ReferenceEqualityComparer.Instance);
            var reached = new Dictionary<int, string>();
            var firsts = new Dictionary<int, string?>();
            var landed = new Dictionary<ParagraphElement, (int Page, string? Chapter)>(ReferenceEqualityComparer.Instance);
            var references = new List<Run>();
            var floats = bodyFloats.ToLookup(_ => _.Page, _ => _.Item);
            for (var index = 0; index < bodies.Count; index++)
            {
                var (items, settings, _, _, _, _, _) = bodies[index];
                foreach (var (paragraph, floating) in PlacedParagraphs(items, floats[index]))
                {
                    if (!floating &&
                        paragraph is {Properties: {ResolvedStyleId: { } id, Numbering.LevelNumber: { } number}} &&
                        id.StartsWith("Heading", StringComparison.Ordinal) &&
                        int.TryParse(id.AsSpan("Heading".Length), out var headingLevel))
                    {
                        reached[headingLevel] = number;
                    }

                    string? chapter = null;
                    if (settings.ChapterStyle is { } level)
                    {
                        if (!firsts.TryGetValue(level, out var first))
                        {
                            first = ChapterHeadings(bodies.Select(_ => _.Items), level) is {Count: > 0} headings ? headings[0].Number : null;
                            firsts[level] = first;
                        }

                        chapter = reached.GetValueOrDefault(level) ?? first;
                    }

                    landed.TryAdd(paragraph, (index, chapter));
                    foreach (var run in paragraph.Runs)
                    {
                        if (run.PageField == PageFieldKind.None ||
                            texts.ContainsKey(run))
                        {
                            continue;
                        }

                        if (run.PageField == PageFieldKind.PageReference)
                        {
                            references.Add(run);
                            continue;
                        }

                        texts[run] = FieldText(run, numbering[index] with
                        {
                            Chapter = chapter,
                            ChapterSeparator = settings.ChapterSeparator
                        }, settings.PageNumberFormat);
                    }
                }
            }

            if (references.Count > 0 &&
                bookmarks is {Count: > 0})
            {
                var marked = new Dictionary<string, ParagraphElement>(StringComparer.Ordinal);
                foreach (var bookmark in bookmarks)
                {
                    if (bookmark.Paragraph is { } paragraph)
                    {
                        marked.TryAdd(bookmark.Name, paragraph);
                    }
                }

                foreach (var run in references)
                {
                    if (run.PageFieldBookmark is { } name &&
                        marked.TryGetValue(name, out var target) &&
                        landed.TryGetValue(target, out var place))
                    {
                        var settings = bodies[place.Page].Settings;
                        texts[run] = (numbering[place.Page] with
                        {
                            Chapter = place.Chapter,
                            ChapterSeparator = settings.ChapterSeparator
                        }).PageText(run.PageFieldNumberFormat ?? settings.PageNumberFormat);
                    }
                }
            }

            return texts;
        }

        // The paragraphs a page's items hold, a line at a time, and then those of what floats on it: the
        // body's floats, a cell's behind-text ones, and WordArt whose text holds a page field, which is
        // drawn as one figure.
        static IEnumerable<(ParagraphElement Paragraph, bool Floating)> PlacedParagraphs(IReadOnlyList<PlacedItem> items, IEnumerable<PlacedItem> floats)
        {
            foreach (var line in DocumentConverter.Lines(items))
            {
                yield return (line.Paragraph.Parsed, false);
            }

            foreach (var item in Beside(items).Concat(floats))
            {
                foreach (var line in DocumentConverter.Lines([item]))
                {
                    yield return (line.Paragraph.Parsed, true);
                }

                foreach (var figure in item is PlacedWordArt ? [item] : Beside([item]))
                {
                    if (figure is PlacedWordArt {Visual: var visual} &&
                        FieldParagraph(visual) is { } paragraph)
                    {
                        yield return (paragraph.Parsed, true);
                    }
                }
            }
        }

        // What DocumentConverter.Lines passes over: the figures among these items, and the floats behind
        // the text of a cell.
        static IEnumerable<PlacedItem> Beside(IEnumerable<PlacedItem> items)
        {
            foreach (var item in items)
            {
                var held = item switch
                {
                    PlacedWordArt => [item],
                    PlacedTableRow row => row.Cells.SelectMany(_ => _.Floats.Concat(Beside(_.Content))),
                    PlacedRotatedGroup group => Beside(group.Items),
                    PlacedClipGroup clip => Beside(clip.Items),
                    PlacedScaledGroup scaled => Beside(scaled.Items),
                    _ => Enumerable.Empty<PlacedItem>()
                };
                foreach (var nested in held)
                {
                    yield return nested;
                }
            }
        }

        static ParagraphElement? FieldParagraph(object wordArt) =>
            wordArt switch
            {
                WordArtElement inline => inline.FieldParagraph,
                FloatingWordArtElement floating => floating.FieldParagraph,
                _ => null
            };

        // Rebuilds what carries a page field, wherever HasPageField looks, each field run through `map`;
        // everything else keeps its identity.
        public static IReadOnlyList<DocumentElement> MapPageFields(IReadOnlyList<DocumentElement> elements, Func<Run, Run> map)
        {
            if (!HasPageField(elements))
            {
                return elements;
            }

            var result = new List<DocumentElement>(elements.Count);
            foreach (var element in elements)
            {
                if (!HasPageField([element]))
                {
                    result.Add(element);
                    continue;
                }

                result.Add(element switch
                {
                    ParagraphElement paragraph => MapPageFields(paragraph, map),
                    TableElement table => MapPageFields(table, map),
                    FloatingTextBoxElement textBox => textBox.WithContent(MapPageFields(textBox.Content, map)),
                    PositionedFrameElement frame => frame.WithContent(MapPageFields(frame.Content, map)),
                    WordArtElement {FieldParagraph: { } text} wordArt => wordArt.WithFields(MapPageFields(text, map)),
                    FloatingWordArtElement {FieldParagraph: { } text} wordArt => wordArt.WithFields(MapPageFields(text, map)),
                    _ => element
                });
            }

            return result;
        }

        static ParagraphElement MapPageFields(ParagraphElement paragraph, Func<Run, Run> map) =>
            paragraph.Rebuilt(
                [
                    .. paragraph.Runs.Select(run =>
                    {
                        if (run.PageField != PageFieldKind.None)
                        {
                            return map(run);
                        }

                        return run.TextBoxes.Any(_ => HasPageField(_.Content))
                            ? run.WithTextBoxes(_ => _.WithContent(MapPageFields(_.Content, map)))
                            : run;
                    })
                ],
                paragraph.Properties);

        static TableElement MapPageFields(TableElement table, Func<Run, Run> map) =>
            table.WithRows(
            [
                .. table.Rows.Select(_ => _.WithCells(
                [
                    .. _.Cells.Select(cell => cell.WithContent(MapPageFields(cell.Content, map), MapPageFields(cell.Floats, map)))
                ]))
            ]);

        // Whether any paragraph among these elements, or in what they hold — a table's cells and what
        // floats in them, a text box, floating or in a line, a frame, WordArt — carries a page field.
        public static bool HasPageField(IReadOnlyList<DocumentElement> elements) =>
            HoldsPageField(elements, static _ => _ != PageFieldKind.None);

        // Whether any of these elements, where HasPageField looks, reads the page total or its
        // section's pages: what a header or footer can only show once the whole flow is laid out
        // (SubstitutePageFields).
        public static bool ReadsPageCount(IReadOnlyList<DocumentElement> elements) =>
            HoldsPageField(elements, static _ => _ is PageFieldKind.NumberOfPages or PageFieldKind.SectionPages);

        static bool HoldsPageField(IReadOnlyList<DocumentElement> elements, Func<PageFieldKind, bool> wanted)
        {
            bool Reads(ParagraphElement? paragraph) =>
                paragraph?.Runs.Any(_ => wanted(_.PageField) || _.TextBoxes.Any(textBox => HoldsPageField(textBox.Content, wanted))) == true;

            return elements.Any(_ => _ switch
            {
                ParagraphElement paragraph => Reads(paragraph),
                TableElement table => table.Rows.Any(row => row.Cells.Any(cell => HoldsPageField(cell.Content, wanted) || HoldsPageField(cell.Floats, wanted))),
                FloatingTextBoxElement textBox => HoldsPageField(textBox.Content, wanted),
                PositionedFrameElement frame => HoldsPageField(frame.Content, wanted),
                WordArtElement or FloatingWordArtElement => Reads(FieldParagraph(_)),
                _ => false
            });
        }

        // Resolves a header's behind-text floating images and shapes to absolute page positions. The
        // full-page decorative frames of letter/label templates are anchored here — page/margin/column
        // horizontally, at the header paragraph vertically — and a header-band-top estimate suffices since
        // they span the whole page. Header/footer text and band tables lay out in LayoutBand.
        // What a page's bands laid out that its header and footer floats stand by: each band paragraph's
        // pre-spacing top (under the paragraph as parsed), where the top margin strip ends — the body's top,
        // HeaderReservedTop — and where the bottom one starts, and the footer's top (MarginStrip).
        readonly record struct BandFrame(Dictionary<ParagraphElement, float> ParagraphTops, float TopStripBottom, float BottomStripTop, float FooterTop);

        // A band's floating art is anchored like a body float but from the band origin — the page edge, the top
        // margin, a margin strip, or a paragraph of the band (paragraphTop). Both band images and
        // band shapes (e.g. cover-letters/10's charcoal banner and its 10%-alpha accent tint) paint behind
        // the band text and the body. A percentage offset (wp14:pctPosHOffset / pctPosVOffset) is that
        // fraction of the page for a page anchor and of the margins' box otherwise, as a body float's is:
        // the fold guides of cards/01, cards/07 and wedding/03 stand at half the page each way.
        static (float X, float Y) BandPosition(
            PageSettings settings,
            (float Top, float Bottom) topStrip,
            (float Top, float Bottom) bottomStrip,
            HorizontalAnchor horizontalAnchor,
            double horizontalOffset,
            double? horizontalPercent,
            VerticalAnchor verticalAnchor,
            double verticalOffset,
            double? verticalPercent,
            MarginStrip? strip,
            float paragraphTop)
        {
            var x = horizontalAnchor == HorizontalAnchor.Page ? 0f : (float) settings.MarginLeft;
            x += horizontalPercent is { } across
                ? (float) (across * (horizontalAnchor == HorizontalAnchor.Page ? settings.WidthPoints : settings.WidthPoints - settings.MarginLeft - settings.MarginRight))
                : (float) horizontalOffset;

            // In a margin strip: from its top by the offset, or aligned in it by the anchor's height.
            if (strip is { } margin)
            {
                var (stripTop, stripBottom) = margin.Bottom ? bottomStrip : topStrip;
                var free = stripBottom - stripTop - (float) margin.AnchorHeightPoints;
                var aligned = margin.Alignment switch
                {
                    StripAlignment.Center => free / 2,
                    StripAlignment.Bottom => free,
                    _ => 0f
                };
                return (x, stripTop + aligned + (float) verticalOffset);
            }

            var y = verticalAnchor switch
            {
                VerticalAnchor.Page => 0f,
                VerticalAnchor.Margin => (float) settings.MarginTop,
                _ => paragraphTop
            };
            y += verticalPercent is { } down
                ? (float) (down * (verticalAnchor == VerticalAnchor.Page ? settings.HeightPoints : settings.HeightPoints - settings.MarginTop - settings.MarginBottom))
                : (float) verticalOffset;
            return (x, y);
        }

        List<PlacedItem> ResolveBandImages(HeaderFooterContent? band, PageNumbering numbering, PageSettings settings, bool isFooter, BandFrame frame)
        {
            if (band == null)
            {
                return [];
            }

            var items = new List<PlacedItem>();
            // A paragraph-anchored band float positions from its paragraph's top, as a body one does. Word
            // lays a footer out upwards from the footer distance, so a footer's paragraphs start that far up
            // plus the footer's height: Word-probed (_probe_bandmargin, a six-line footer on exact 20pt lines
            // ending 36pt above the page's foot): a rectangle at offset 0 from the third paragraph stood at
            // 676pt, the third paragraph's top, and in the header at 76pt. A float whose paragraph the band
            // did not lay out falls back to the band's top.
            var bandTop = isFooter
                ? frame.FooterTop
                : (float) settings.HeaderDistance;

            (float X, float Y) Position(HorizontalAnchor horizontalAnchor, double horizontalOffset, double? horizontalPercent, VerticalAnchor verticalAnchor, double verticalOffset, double? verticalPercent, MarginStrip? strip, ParagraphElement? anchor, DocumentElement element)
            {
                var (x, y) = BandPosition(
                    settings,
                    (0, frame.TopStripBottom),
                    (frame.BottomStripTop, (float) settings.HeightPoints),
                    horizontalAnchor,
                    horizontalOffset,
                    horizontalPercent,
                    verticalAnchor,
                    verticalOffset,
                    verticalPercent,
                    strip,
                    anchor != null && frame.ParagraphTops.TryGetValue(anchor.Parsed, out var paragraphTop) ? paragraphTop : bandTop);
                var (groupX, groupY) = GroupShift(element);
                return (x + groupX, y + groupY);
            }

            // A text box in a band reads this page's number, as the band's own text does.
            var elements = SubstitutePageFields(band.Elements, numbering, settings.PageNumberFormat);
            for (var index = 0; index < elements.Count; index++)
            {
                var element = elements[index];

                // The parser puts a paragraph's floats just ahead of it, so a float's paragraph is the next one.
                ParagraphElement? anchor = null;
                for (var next = index + 1; next < elements.Count && anchor == null; next++)
                {
                    anchor = elements[next] as ParagraphElement;
                }

                // Front-of-text band images are admitted, as band shapes are below: a header logo is
                // usually behindDoc="0" (Word's default), and the band paints under the body either way.
                if (element is FloatingImageElement image &&
                    IsDrawable(image))
                {
                    var (imageX, imageY) = Position(image.HorizontalAnchor, image.HorizontalPositionPoints, image.HorizontalPositionPercent, image.VerticalAnchor, image.VerticalPositionPoints, image.VerticalPositionPercent, image.VerticalStrip, anchor, image);
                    items.AddRange(PlaceImageItems(image, imageX, imageY));
                }
                else if (element is FloatingShapeElement shape)
                {
                    var (shapeX, shapeY) = Position(shape.HorizontalAnchor, shape.HorizontalPositionPoints, shape.HorizontalPositionPercent, shape.VerticalAnchor, shape.VerticalPositionPoints, shape.VerticalPositionPercent, shape.VerticalStrip, anchor, shape);
                    // Front-of-text band shapes are admitted too (cards/05's 0.5pt fold-guide rules).
                    if (shape.ImageData != null ||
                        shape.HasFill ||
                        shape.LineColorHex != null)
                    {
                        items.AddRange(ShapeItems(shape, shapeX, shapeY));
                    }
                }
                // A band's floating WordArt — a warped title, a watermark — is placed as PlaceFloatingWordArt
                // places a body one, from the band's anchors.
                else if (element is FloatingWordArtElement wordArt)
                {
                    var (boxX, boxY) = Position(wordArt.HorizontalAnchor, wordArt.HorizontalPositionPoints, wordArt.HorizontalPositionPercent, wordArt.VerticalAnchor, wordArt.VerticalPositionPoints, wordArt.VerticalPositionPercent, wordArt.VerticalStrip, anchor, wordArt);
                    items.AddRange(FloatingWordArtItems(wordArt, boxX, boxY));
                }
                // A band text box places its chrome and content as PlaceTextBox does a body one.
                else if (element is FloatingTextBoxElement declaredBox)
                {
                    var textBox = TextBoxSize.Of(declaredBox, measurer);
                    var (boxX, boxY) = Position(textBox.HorizontalAnchor, textBox.HorizontalPositionPoints, textBox.HorizontalPositionPercent, textBox.VerticalAnchor, textBox.VerticalPositionPoints, textBox.VerticalPositionPercent, textBox.VerticalStrip, anchor, textBox);
                    items.AddRange(TextBoxItems(textBox, boxX, boxY));
                }
            }

            return items;
        }

        // A text box standing on its own at (boxX, boxY), at the size it is drawn (TextBoxSize) — its chrome as
        // a shape, then its content, turned with the box.
        List<PlacedItem> TextBoxItems(FloatingTextBoxElement textBox, float boxX, float boxY)
        {
            var items = new List<PlacedItem>();
            if (textBox.Chrome() is { } chrome)
            {
                items.AddRange(ShapeItems(chrome, boxX, boxY));
            }

            items.AddRange(TextBoxText(textBox, boxX, boxY));
            return items;
        }

        // Table X within the current column, by w:jc alignment: centred and right collapse the indent into
        // the slack, left applies w:tblInd (non-floating). The slack may be NEGATIVE — a table wider than
        // the column centres on the column's centre and right-aligns to its right edge, overhanging the
        // margins (Word-read on _probe_wide15: a 630pt table centred on a 468pt column spans −9 to 621pt,
        // right-aligned it ends at the column's 540).
        float ComputeTableX(TableElement table, float tableWidth)
        {
            var slack = columnWidth - tableWidth;
            var tableX = table.Properties.Alignment switch
            {
                TextAlignment.Center => ColumnLeft + slack / 2,
                TextAlignment.Right => ColumnLeft + slack + (float) table.Properties.Shifts.RightAligned,
                _ => ColumnLeft + (float) (table.Properties.IndentPoints + table.Properties.Shifts.Indented)
            };
            return FromItsStart(table, tableX, tableWidth, ColumnLeft, columnWidth);
        }

        // What Word puts on a whole pixel for a centred or right-aligned table (PlacedTableRow.GridOrigin):
        // the outer edge of its first rule from compatibility mode 15, else the left of its room.
        static float AlignedOrigin(TableElement table, float tableX, float areaLeft)
        {
            if (table.Properties.Shifts.OuterEdge is { } outerEdge)
            {
                return tableX - (float) outerEdge;
            }

            return areaLeft;
        }

        // PlacedTableRow.GridOrigin of a table in the page's flow, whose leftmost grid line is at tableX.
        float FlowOrigin(TableElement table, float tableX, float tableWidth)
        {
            var properties = table.Properties;
            if (properties.Alignment is TextAlignment.Center or TextAlignment.Right)
            {
                return AlignedOrigin(table, tableX, ColumnLeft);
            }

            var indent = (float) (properties.IndentPoints + properties.Shifts.Indented);
            if (properties.IsRightToLeft)
            {
                return tableX + tableWidth + indent;
            }

            return tableX - indent;
        }

        // Advances to the next column or page when the height will not fit in the space left (a 2% rounding
        // slack via HasSpaceFor), unless already at a region top or the height exceeds a whole column.
        // Returns whether it broke.
        bool EnsureSpaceFor(float height)
        {
            if (height > contentHeight || atRegionTop || HasSpaceFor(height))
            {
                return false;
            }

            AdvanceColumnOrPage();
            return true;
        }

        bool HasSpaceFor(float height) => y + height <= contentBottom + contentHeight * 0.02f;

        // Keep with next (w:keepNext) holds an element's end on the page of what follows it: a paragraph's
        // last line with the next element's first, a kept table row with the row below it — or, the last
        // row, with what follows the table. Word-probed over COM, each paragraph's and row's page read back:
        //
        //   - a kept paragraph that can split carries only its widow tail over: six lines went 4/2 and four
        //     went 2/2, one line crossing without widow control. One that cannot split — three lines under
        //     widow control, or keep-lines — moves whole;
        //   - a chain of kept paragraphs moves as one, an empty paragraph in it included;
        //   - a row keeps exactly when the FIRST paragraph of its FIRST cell does. Keep-with-next in the
        //     second or third cell, or on the first cell's second paragraph, left the row unkept. A row
        //     that continues a merge there is held by the empty paragraph of that continuation, and
        //     nothing else about a merge holds its rows together (_probe_merge2);
        //   - a kept last row goes over with what follows and the table splits before it; a table whose
        //     every row keeps moves whole;
        //   - nothing is kept across a page break or a page-break-before;
        //   - a chain is never pushed off a region top — the only abandonment. One taller than a page is
        //     still pushed off a part-filled one and then breaks where it must (sixty kept one-line
        //     paragraphs left five lines of page 1 empty and ran on to page 3).
        //
        // Word walks a break back to the nearest legal point before it. Placement here is forward, which
        // comes to the same thing: at each legal point, what has to follow it unbroken must fit, or the
        // break lands there. The widow/orphan rules already work that way inside a paragraph; keep extends
        // the unbroken run past the element's end by KeepAfter.
        static bool KeepsWithNext(DocumentElement element) =>
            element switch
            {
                ParagraphElement paragraph => paragraph.Properties.KeepNext,
                ContentControlElement {CellParagraph: { } paragraph} => paragraph.Properties.KeepNext,
                TableElement {Properties.IsFloating: false, Rows.Count: > 0} table => RowKeeps(table.Rows[^1]),
                _ => false
            };

        static bool RowKeeps(TableRow row) =>
            row.Cells is [{Content: [ParagraphElement {Properties.KeepNext: true}, ..]}, ..];

        // The body elements Run places in the flow — the ones that can part two others, or be kept to
        // them. The rest (floats, a floating table, a text frame, a content control with no paragraph, the element
        // kinds Run does not place) take no flow space and pass between elements without parting them.
        static bool TakesFlowSpace(DocumentElement element) =>
            element is ParagraphElement or
                ContentControlElement {CellParagraph: not null} or
                TableElement {Properties.IsFloating: false} or
                PageBreakElement or
                ColumnBreakElement or
                SectionBreakElement or
                WordArtElement or
                HorizontalRuleElement;

        // How far past an element's end the page has to reach for it to keep with what follows: the
        // spacing between, then what follows up to its first legal break — a paragraph's opening lines
        // the orphan rule holds together, a table's rows up to its first unkept one — and on into the
        // element after that when what follows cannot break at all and keeps with next itself. The last
        // line counts only as much of itself as has to clear the bottom margin, as when it is placed.
        // Zero when the element does not keep with next, or nothing follows it this side of a break.
        float KeepAfter(IReadOnlyList<DocumentElement> elements, int index)
        {
            if (!KeepsWithNext(elements[index]))
            {
                return 0;
            }

            var previous = FlowParagraph(elements[index])?.Properties;
            var previousAfter = (float) (previous?.SpacingAfterPoints ?? 0);
            var previousContextual = previous?.ContextualSpacing ?? false;
            var previousIsParagraph = previous != null;
            var previousStyle = previous == null ? null : ParagraphGap.StyleKey(previous);

            // Measured down from the element's end: the bottom of the last line or row counted, and how
            // much of that last line may overhang the margin (an auto multiple's added leading).
            var bottom = 0f;
            var overhang = 0f;
            for (var next = index + 1; next < elements.Count; next++)
            {
                // Past a whole region it cannot fit whatever else follows, and the verdict is the same.
                if (bottom > contentHeight)
                {
                    break;
                }

                var element = elements[next];
                if (!TakesFlowSpace(element))
                {
                    continue;
                }

                if (element is PageBreakElement or ColumnBreakElement or SectionBreakElement)
                {
                    break;
                }

                if (FlowParagraph(element) is { } paragraph)
                {
                    var properties = paragraph.Properties;
                    if (properties.PageBreakBefore)
                    {
                        break;
                    }

                    var (keptAfter, keptBefore) = ParagraphGap.Between(previousAfter, previousContextual, previousStyle, previousIsParagraph, properties);
                    bottom += keptAfter + keptBefore;
                    overhang = 0;

                    // A paragraph splits after its orphan lines when the widow lines are left for the next
                    // region, so only those opening lines are held; one that cannot split is held whole.
                    var lines = measurer.LayoutLineContents(paragraph, columnWidth);
                    var together = properties.WidowControl ? 2 : 1;
                    var splits = !properties.KeepLines &&
                                 lines.Count >= together * 2;
                    var held = splits ? together : lines.Count;
                    for (var line = 0; line < held; line++)
                    {
                        bottom += lines[line].Height;
                    }

                    if (held > 0)
                    {
                        overhang = lines[held - 1].Overhang;
                    }

                    if (splits || !properties.KeepNext)
                    {
                        break;
                    }

                    previousAfter = (float) properties.SpacingAfterPoints;
                    previousContextual = properties.ContextualSpacing;
                    previousIsParagraph = true;
                    previousStyle = ParagraphGap.StyleKey(properties);
                    continue;
                }

                if (element is TableElement table)
                {
                    // An empty table places nothing.
                    var colCount = TableLayout.GetColumnCount(table);
                    if (table.Rows.Count == 0 || colCount == 0)
                    {
                        continue;
                    }

                    // A table has no spacing-before: the previous paragraph's after is the gap. Rows count
                    // whole — a row is placed against the hard bottom.
                    var (colWidths, rowHeights) = TableGeometry(table, colCount, columnWidth);
                    bottom += previousAfter;
                    overhang = 0;
                    var bound = true;
                    for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                    {
                        var row = table.Rows[rowIndex];
                        if (!RowKeeps(row))
                        {
                            bottom += HeldOfRow(table, rowIndex, colWidths, rowHeights[rowIndex]);
                            bound = false;
                            break;
                        }

                        bottom += rowHeights[rowIndex];
                    }

                    if (!bound)
                    {
                        break;
                    }

                    previousAfter = 0;
                    previousContextual = false;
                    previousIsParagraph = false;
                    previousStyle = null;
                    continue;
                }

                // Other flow content — a rule, WordArt, a frame — keeps with nothing, so it ends the chain.
                break;
            }

            return Math.Max(0f, bottom - overhang);
        }

        // The measuring of the tables KeepAfter reaches from an element, as steps (TableGeometrySteps),
        // for the flow to take before it asks KeepAfter: a heading or a caption keeps with the table
        // under it, KeepAfter measures that table whole to add its kept rows up, and a table pages long
        // would be one piece of work inside the heading's own step. KeepAfter then finds it measured.
        //
        // The walk is KeepAfter's, less what takes a paragraph's lines to know (whether it can split,
        // which ends the chain), so this can reach a table KeepAfter stops short of. That table is
        // then measured a little early and no differently: its geometry is the table's, the width's
        // and the measurer's alone, and the flow measures it at this width when it comes to it.
        IEnumerable<int> KeptTableSteps(IReadOnlyList<DocumentElement> elements, int index)
        {
            if (!KeepsWithNext(elements[index]))
            {
                yield break;
            }

            for (var next = index + 1; next < elements.Count; next++)
            {
                var element = elements[next];
                if (!TakesFlowSpace(element))
                {
                    continue;
                }

                if (FlowParagraph(element) is { } paragraph)
                {
                    if (paragraph.Properties.PageBreakBefore ||
                        !paragraph.Properties.KeepNext)
                    {
                        yield break;
                    }

                    continue;
                }

                if (element is not TableElement table)
                {
                    yield break;
                }

                var colCount = TableLayout.GetColumnCount(table);
                if (table.Rows.Count == 0 || colCount == 0)
                {
                    continue;
                }

                foreach (var row in TableGeometrySteps(table, colCount, columnWidth))
                {
                    yield return row;
                }

                // KeepAfter goes on past a table only when every row of it keeps with the next.
                if (!RowKeeps(table.Rows[^1]))
                {
                    yield break;
                }
            }
        }

        // The flow space under a paragraph that closes its border box — the bottom edge's w:space and rule,
        // as FlushBorderRun charges them — or zero when it does not close one: it draws no bottom edge, or
        // the next flow element is a paragraph in the same border group, which extends the box so the rule
        // is drawn under that one instead. A page break before the next paragraph closes the box here.
        static float ClosingBorderReserve(IReadOnlyList<DocumentElement> elements, int index)
        {
            var properties = FlowParagraph(elements[index])?.Properties;
            if (properties?.Borders is not {HasAnyBorder: true} borders)
            {
                return 0;
            }

            var reserve = EdgeReserve(borders.Bottom, properties.BorderBottomSpacePoints);
            if (reserve <= 0)
            {
                return 0;
            }

            for (var next = index + 1; next < elements.Count; next++)
            {
                if (!TakesFlowSpace(elements[next]))
                {
                    continue;
                }

                if (FlowParagraph(elements[next])?.Properties is
                    {
                        PageBreakBefore: false
                    } following &&
                    properties.SharesBorderGroupWith(following))
                {
                    return 0;
                }

                break;
            }

            return reserve;
        }

        // The space a paragraph keeps after it against what follows, which its last line has to fit above a
        // page's footnotes with (PlaceParagraph). Zero in a document without footnotes, where nothing asks.
        float SpaceAboveNotes(IReadOnlyList<DocumentElement> elements, int index)
        {
            if (notes is not {Footnotes.Count: > 0} ||
                FlowParagraph(elements[index])?.Properties is not {SpacingAfterPoints: > 0} properties)
            {
                return 0;
            }

            var space = SpaceAbove.Paragraph(properties);
            for (var next = index + 1; next < elements.Count; next++)
            {
                var element = elements[next];
                if (!TakesFlowSpace(element))
                {
                    continue;
                }

                if (FlowParagraph(element) is { } following)
                {
                    return space.Between(following.Properties).After;
                }

                return element is TableElement table ? space.BeforeTable(table) : space.After;
            }

            return space.After;
        }

        // The paragraph a body element places as flow: a paragraph, or a content control's synthetic one.
        static ParagraphElement? FlowParagraph(DocumentElement element) =>
            element switch
            {
                ParagraphElement paragraph => paragraph,
                ContentControlElement {CellParagraph: { } control} => control,
                _ => null
            };

        // How many of a kept paragraph's remaining lines stay when its tail has to go over with what
        // follows: all but the widow tail (two lines, one without widow control), none when that would
        // orphan the line left behind or keep-lines holds the paragraph whole.
        static int KeptLines(ParagraphProperties properties, int remaining)
        {
            if (properties.KeepLines)
            {
                return 0;
            }

            var kept = remaining - (properties.WidowControl &&
                                    remaining >= 2
                ? 2
                : 1);
            if (properties.WidowControl &&
                kept == 1)
            {
                return 0;
            }

            return Math.Max(0, kept);
        }

        // The height of the kept run of rows starting at `start`: the row, and each row below it for as
        // long as the row above keeps with it, then — when the run
        // reaches the last row and that row keeps — whatever the table keeps with.
        float KeptRun(TableElement table, float[] colWidths, float[] rowHeights, int start, float keepAfter)
        {
            var run = 0f;
            for (var rowIndex = start; rowIndex < table.Rows.Count; rowIndex++)
            {
                var row = table.Rows[rowIndex];
                if (rowIndex + 1 == table.Rows.Count)
                {
                    if (RowKeeps(row))
                    {
                        return run + rowHeights[rowIndex] + keepAfter;
                    }

                    return run + HeldOfRow(table, rowIndex, colWidths, rowHeights[rowIndex]);
                }

                if (!RowKeeps(row))
                {
                    return run + HeldOfRow(table, rowIndex, colWidths, rowHeights[rowIndex]);
                }

                run += rowHeights[rowIndex];
            }

            return run;
        }

        // How much of the row that ends a kept chain has to land with it: the whole row when it cannot
        // split, otherwise only an opening fragment — the chain then ends at the row's first line break,
        // not its bottom. Word splits a long unkept row under a kept heading and header row at the foot of
        // the page rather than moving the three over together (Papyrine/Morph#195).
        //
        // The opening is what PlaceSplitRow would accept as a first fragment: each cell's padding and the
        // row's edges around its first paragraph's opening lines — the two the orphan rule holds together,
        // or the whole paragraph when it cannot split — and never less than a declared floor, which a
        // split owes its first piece, nor than the sliver a fragment needs to start at all.
        float HeldOfRow(TableElement table, int rowIndex, float[] colWidths, float rowHeight)
        {
            var row = table.Rows[rowIndex];
            if (!CanSplitRow(table, row) ||
                TableHeightCalculator.IsPinnedExact(row))
            {
                return rowHeight;
            }

            var colCount = colWidths.Length;
            var opening = 0f;
            var gridColIndex = row.GridBefore;
            foreach (var cell in row.Cells)
            {
                if (gridColIndex >= colCount)
                {
                    break;
                }

                var cellWidth = 0f;
                for (var offset = 0;
                     offset < cell.Properties.GridSpan &&
                     gridColIndex + offset < colCount;
                     offset++)
                {
                    cellWidth += colWidths[gridColIndex + offset];
                }

                gridColIndex += cell.Properties.GridSpan;

                // Merged text asks nothing of the rows it runs down.
                if (cell.Properties.VerticalMerge != VerticalMergeType.None)
                {
                    continue;
                }

                var padding = TableLayout.GetEffectivePadding(cell.Properties, table.Properties, row);
                if (cell.Content is not [ParagraphElement paragraph, ..])
                {
                    // A cell opening on anything but a paragraph is not measured line by line here.
                    return rowHeight;
                }

                var properties = paragraph.Properties;
                var lines = measurer.LayoutLineContents(paragraph, cellWidth - (float) (padding.Left + padding.Right));
                var together = properties.WidowControl ? 2 : 1;
                var held = !properties.KeepLines &&
                           lines.Count >= together * 2
                    ? together
                    : lines.Count;
                var cellOpening = (float) (padding.Top + padding.Bottom + properties.SpacingBeforePoints);
                for (var line = 0; line < held; line++)
                {
                    cellOpening += lines[line].Height;
                }

                opening = Math.Max(opening, cellOpening);
            }

            opening += TableHeightCalculator.TopEdgeReserve(table, colCount, rowIndex) +
                       TableHeightCalculator.HorizontalBorderWidth(table, colCount, rowIndex, top: false);
            if (TableLayout.DeclaredRowHeight(row, table.Properties) is { } declared)
            {
                opening = Math.Max(opening, declared);
            }

            return Math.Min(rowHeight, Math.Max(opening, minFragmentHeight));
        }

        // Whether every kept run of a table placed whole from here fits where it would land. The run the
        // table opens with is exempt where the table cannot move: at a region top, or kept to what
        // precedes it.
        bool KeptRowsFit(TableElement table, float[] colWidths, float[] rowHeights, float keepAfter)
        {
            var top = y;
            for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                var row = table.Rows[rowIndex];
                var startsRun = rowIndex == 0
                    ? !atRegionTop &&
                      !keptBefore
                    : !RowKeeps(table.Rows[rowIndex - 1]);
                if (startsRun &&
                    RowKeeps(row) &&
                    top + KeptRun(table, colWidths, rowHeights, rowIndex, keepAfter) > contentBottom)
                {
                    return false;
                }

                top += rowHeights[rowIndex];
            }

            return true;
        }

        static bool HasExactRow(TableElement table)
        {
            foreach (var row in table.Rows)
            {
                if (row.IsExactHeight)
                {
                    return true;
                }
            }

            return false;
        }

        // The X offset that aligns a line of the given width within the available width. Centre and right
        // shift the whole line; left and justify sit at the left edge (justify's inter-word slack is a
        // later slice). A line wider than the available width (rare — an unbreakable word) is not shifted,
        // unless <paramref name="allowOverhang"/> — a spreadsheet cell that must not wrap, where the line
        // is MEANT to be wider and the alignment says which way it grows. Word has no such case: its
        // over-long line is an unbreakable word that would look no better hanging off the left margin,
        // whereas Excel's right-aligned label ends at its column and runs backwards over the empty cells
        // beside it (modern-corporate-blue's "Client Company Name", 96pt of text in a 90.75pt column).
        static float AlignmentOffset(TextAlignment alignment, float availableWidth, float lineWidth, bool allowOverhang = false)
        {
            var slack = availableWidth - lineWidth;
            if (slack <= 0 &&
                !allowOverhang)
            {
                return 0;
            }

            return alignment switch
            {
                TextAlignment.Center => slack / 2,
                TextAlignment.Right => slack,
                _ => 0
            };
        }

        // Where a line stands in the room it has from its start: its exact left, which its pictures keep, and
        // where its text is drawn, on a whole pixel of Word's grid (WordPixel). The edge of what holds the
        // paragraph (the column, or a cell inside its margin) is put on a pixel, and its indent is whole pixels
        // from there: labels/01's cells begin their text at pixel 136.58 and indent it 7.92, which Word draws at
        // 145, not at the 144.5 they come to. The room is whole pixels too, whatever pixels its two ends are
        // nearest: a right-aligned line starts what is left of it in, and a centred one half that, an odd pixel
        // left over at the right. cards/08's two cells, 630.5 and 630 pixels wide, centre one text at 181 and
        // 810. XPS-read (2026-12-24) on _probe_cells3 to 6, indents, first lines and right indents stepped a
        // twip at a time under each alignment, and on the 2,418 lines of 26 corpus documents, where it puts 33
        // left-aligned and 17 right-aligned lines of cells on Word's pixel that adding up first does not.
        (float Left, float TextStart) LineStart(ParagraphProperties properties, TextAlignment alignment, float indentLeft, float firstLineShift, float room, float lineWidth, bool allowOverhang = false)
        {
            var start = indentLeft + StartShift(properties, firstLineShift);
            var offset = AlignmentOffset(alignment, room, lineWidth, allowOverhang);
            if (!compatibility.DrawsOnWordPixels ||
                offset < 0)
            {
                return (start + offset, OnWordPixel(start + offset));
            }

            var textStart = IndentedPixel(start, start - indentLeft + properties.LeftIndentPoints);
            if (offset == 0)
            {
                return (start, textStart);
            }

            return (start + offset, textStart + SlackBefore(alignment, room, lineWidth));
        }

        static float SlackBefore(TextAlignment alignment, float room, float lineWidth)
        {
            var slack = Math.Max(0, WordPixel.Nearest(room) - lineWidth);
            return (float) WordPixel.Down(alignment == TextAlignment.Center ? slack / 2 : slack);
        }

        // Where the text of a stretch beside a float stands in it, aligned in the room the stretch has. At a
        // float's edge the text starts on the pixel nearest it, the indents having no part in where that is.
        (float Left, float TextStart) LineStart(ParagraphProperties properties, RowStretch stretch, bool isLast)
        {
            var alignment = PlacedAlignment(properties, 0, isLast ? 1 : int.MaxValue);
            var width = stretch.Line.Width;
            if (!stretch.AtFloat)
            {
                return LineStart(properties, alignment, stretch.Left, stretch.Shift, stretch.Room, width);
            }

            var offset = AlignmentOffset(alignment, stretch.Room, width);
            if (offset == 0 ||
                !compatibility.DrawsOnWordPixels)
            {
                return (stretch.Left + offset, OnWordPixel(stretch.Left + offset));
            }

            return (stretch.Left + offset, OnWordPixel(stretch.Left) + SlackBefore(alignment, stretch.Room, width));
        }

        // A paragraph's shading behind one line of it: as wide as the paragraph, or as the stretch a float leaves
        static PlacedShading Shading(string color, RowStretch? stretch, float left, float top, float width, float height)
        {
            if (stretch is { } beside)
            {
                return new(beside.ShadeLeft, top, beside.ShadeRight - beside.ShadeLeft, height, color);
            }

            return new(left, top, width, height, color);
        }

        // Where Word draws what stands at `points`, `indent` in from the edge of what holds the paragraph:
        // each of the two on a whole pixel.
        float IndentedPixel(float points, double indent)
        {
            if (compatibility.DrawsOnWordPixels)
            {
                return (float) (WordPixel.Nearest(points - indent) + WordPixel.Nearest(indent));
            }

            return points;
        }

        // A position on the whole pixel Word draws it at (WordPixel), on a page drawn as Word draws one.
        float OnWordPixel(float points)
        {
            if (compatibility.DrawsOnWordPixels)
            {
                return (float) WordPixel.Nearest(points);
            }

            return points;
        }

        // Only the FIRST line of a paragraph moves off the block's LeftIndent: w:firstLine shifts it right,
        // w:hanging outdents it left (toward the outer margin). Subsequent lines sit at the LeftIndent. Both
        // indents are zero for a plain paragraph. The measurer re-sizes the first line by the same amount so
        // the wrap and the paint agree. A LIST paragraph is exempt: its hanging indent positions the marker
        // (see MarkerRun) while the text stays at the LeftIndent on every line, so the text must not shift.
        static float FirstLineIndentOffset(ParagraphProperties properties, int lineIndex)
        {
            if (lineIndex == 0 &&
                properties.Numbering is not {TakesRoom: true})
            {
                return (float) (properties.FirstLineIndentPoints - properties.HangingIndentPoints);
            }

            return 0f;
        }

        // How far the first line's indent moves the line's left edge: all of it, except in a
        // right-to-left paragraph (w:bidi), whose first line is indented from the right, where the
        // indent only narrows the room the line is aligned in (_probe_bidi: firstLine="1440" ends the
        // first line an inch short of the right margin and leaves the second at it).
        static float StartShift(ParagraphProperties properties, float firstLineShift)
        {
            if (properties.IsRightToLeft)
            {
                return 0;
            }

            return firstLineShift;
        }

        // The alignment a line is placed by. The last line of a justified right-to-left paragraph is not
        // stretched and ends at the right, as Word sets it (_probe_bidi: at 1123 of a 1125 margin); its
        // other lines fill the measure, so they place at no offset as a justified line does. A caller
        // that does not know how many lines the paragraph has passes -1 and leaves it at the left.
        static TextAlignment PlacedAlignment(ParagraphProperties properties, int lineIndex, int lineCount)
        {
            if (properties is {IsRightToLeft: true, Alignment: TextAlignment.Justify} && lineIndex == lineCount - 1)
            {
                return TextAlignment.Right;
            }

            return properties.Alignment;
        }

        // The runs to paint for a line: its text run segments, plus — on the first line of a list
        // paragraph — the list marker positioned in the hanging-indent gutter to the left of the text, or at
        // markerX where a float has moved it and the text with it.
        PlacedRun[] LineRuns(ParagraphElement paragraph, LaidOutLine line, int lineIndex, float lineLeft, float textStart, float? markerX = null)
        {
            if (lineIndex == 0 &&
                paragraph.Properties.Numbering is {TakesRoom: true} numbering)
            {
                if (markerX is { } moved)
                {
                    var movedMarker = MarkerRuns(paragraph, numbering, OnWordPixel(moved), textStart).ToList();
                    FillBox.Lay(movedMarker, measurer.FontBox);
                    return [.. movedMarker, .. MapRuns(line, textStart)];
                }

                // The marker and the FIRST line's text where the level's suffix puts them
                // (CanonicalParagraphMeasurer.MarkerPlacement, whose text shift the wrap
                // narrowed the first line by).
                var (markerOffset, shift) = measurer.MarkerPlacement(paragraph);
                var indent = paragraph.Properties.LeftIndentPoints;
                var textX = shift == 0 ? textStart : IndentedPixel(lineLeft + shift, indent + shift);
                var text = MapRuns(line, textX);
                var marker = MarkerRuns(paragraph, numbering, IndentedPixel(lineLeft + markerOffset, indent + markerOffset), textX).ToList();
                FillBox.Lay(marker, measurer.FontBox);
                return [.. marker, .. text];
            }

            return MapRuns(line, textStart);
        }

        // The list marker as a placed run: its text in the bullet or number font, a hanging indent to the
        // left of the text (or right-aligned just before it when there is no hanging indent). The
        // paragraph's LeftIndent already sets the text edge, so the marker offsets back from there. A
        // marker its font lacks some of is a run for each font it is in.
        //
        // Its highlight and shading go on over the tab after it, to the text at textX, and so does the line that
        // marks an inserted or deleted one, but no other line of its own (Word 16's XPS, 2026-12-27).
        IEnumerable<PlacedRun> MarkerRuns(ParagraphElement paragraph, NumberingInfo numbering, float markerX, float textX)
        {
            if (numbering.Text.Length == 0)
            {
                yield break;
            }

            var markerProperties = measurer.Drawn(CanonicalParagraphMeasurer.MarkerProperties(paragraph, numbering));
            var baselineShift = measurer.MarkerShift(markerProperties);
            foreach (var (text, properties) in measurer.InFonts(numbering.Text, markerProperties))
            {
                var width = measurer.MeasureRunWidth(text, properties);
                var placed = new PlacedRun(markerX, width, text, properties, BaselineShift: baselineShift, Glyphs: measurer.Glyphs(properties, text), Strike: measurer.Strike(properties));
                markerX += width;
                if (!TextRelief.Applies(properties))
                {
                    yield return placed;
                    continue;
                }

                foreach (var copy in TextRelief.Draw(placed))
                {
                    yield return copy;
                }
            }

            var revised = markerProperties.Revision != TrackedRevision.None;
            if (textX > markerX &&
                numbering.Suffix == ListMarkerSuffix.Tab &&
                (revised || markerProperties.BackgroundColorHex != null))
            {
                yield return new(
                    markerX,
                    textX - markerX,
                    " ",
                    markerProperties with
                    {
                        Underline = revised && markerProperties.Underline,
                        Strikethrough = revised && markerProperties.Strikethrough,
                        DoubleStrikethrough = false,
                        CharacterScalePercent = 100
                    },
                    InkOnly: true,
                    Strike: measurer.Strike(markerProperties));
            }
        }

        // Word's change bar beside a revised line (PlacedLine.ChangeBar). Word-probed (_probe_changebars:
        // three-line 16pt paragraphs each carrying one kind of revision, then with 24pt before and after):
        // a run inserted, deleted or reformatted bars its own line; a paragraph's changed properties bar its
        // first line and its revised mark its last. A first-line bar takes in the space the paragraph keeps
        // before it, from spaceTop (the excess over the previous after, ParagraphGap; none at a page top),
        // and a last-line bar the paragraph's space after.
        static (float Top, float Bottom)? ChangeBar(ParagraphElement paragraph, int lineIndex, int lineCount, IReadOnlyList<PlacedRun> runs, IReadOnlyList<LaidOutImage> images, float top, float height, float? spaceTop, double after)
        {
            var first = lineIndex == 0;
            var last = lineIndex == lineCount - 1;
            if (!runs.Any(_ => _.Properties.IsRevisionMark) &&
                !images.Any(_ => _.Revision != null) &&
                !(first && paragraph.PropertiesRevised) &&
                !(last && paragraph.MarkRevised))
            {
                return null;
            }

            var barTop = first && spaceTop is { } space && space < top ? space : top;
            return (barTop, top + height + (last ? (float) after : 0));
        }

        // What Word draws over a picture in the line that a tracked change inserted or deleted, in the
        // revision colour and over the picture: an inserted one is underlined as its run's text would be,
        // and a deleted one struck through its middle, across its width, by a rule of pictureStrike points
        // whatever the picture's size or its run's (_probe_tracked_pictures: pictures 40 to 150pt tall in
        // 8, 12 and 24pt runs, read from Word's XPS, 2026-12-06). A floating picture is drawn as it is.
        static IEnumerable<PlacedShading> RevisionRules(LaidOutLine line, PlacedLine placed)
        {
            for (var index = 0; index < line.Images.Count; index++)
            {
                if (line.Images[index].Revision is not { } revision)
                {
                    continue;
                }

                var image = placed.Images[index];
                var color = revision.ColorHex ?? "000000";
                if (revision.Strikethrough)
                {
                    yield return new(image.X, image.Y + image.Height / 2 - pictureStrike / 2, image.Width, pictureStrike, color);
                }

                if (!revision.Underline)
                {
                    continue;
                }

                var underline = revision with
                {
                    Strikethrough = false,
                    DoubleStrikethrough = false
                };
                var rules = new List<TextDecorations.Rule>();
                TextDecorations.Collect(underline, "", image.X, image.Width, placed.Baseline, placed.Baseline - placed.Y, _ => 0, rules, []);
                foreach (var rule in rules)
                {
                    yield return new(rule.X0, rule.Y - rule.Thickness / 2, rule.X1 - rule.X0, rule.Thickness, revision.UnderlineColorHex ?? color);
                }
            }
        }

        // Where a line is drawn, against where the flow lays it (y and baseline): a line Word lays out
        // reserving nothing but draws as reserving (LaidOutLine.DrawPad) is drawn as tall as a reserving
        // line, its baseline the reserve lower, and every later line of its paragraph lower by the whole
        // growth — drawShift carries that down the paragraph. The flow itself never moves.
        static (float Y, float Height, float Baseline) DrawnLine(LaidOutLine line, float y, float baseline, ref float drawShift)
        {
            var top = y + drawShift;
            if (line.DrawPad <= 0)
            {
                return (top, line.Height, baseline + drawShift);
            }

            var growth = (float) BorderStroke.LineGrowth(line.DrawPad);
            var drawn = (top, line.Height + growth, baseline + drawShift + line.DrawPad);
            drawShift += growth;
            return drawn;
        }

        // Projects a laid-out line's run segments to placed runs at absolute X (the line's left edge plus
        // each segment's canonical offset). Shared by page-flow and cell-flow line placement. A line drawn
        // as reserving (LaidOutLine.DrawPad) draws its boxes as reserving runs do, round the font box.
        PlacedRun[] MapRuns(LaidOutLine line, float lineLeft)
        {
            var runs = new List<PlacedRun>(line.Runs.Count);
            foreach (var run in line.Runs)
            {
                var placed = new PlacedRun(lineLeft + run.X, run.Width, run.Text, run.Properties, run.Leader, run.BaselineShift, run.BorderInside && line.DrawPad <= 0, GlyphX: run.GlyphX, Glyphs: run.Glyphs, Strike: measurer.Strike(run.Properties));

                // An embossed or imprinted run is drawn as three copies of itself (TextRelief).
                if (TextRelief.Applies(run.Properties))
                {
                    runs.AddRange(TextRelief.Draw(placed));
                }
                else
                {
                    runs.Add(placed);
                }
            }

            FillBox.Lay(runs, measurer.FontBox);

            // The marks of w:em, after the line's text so that what spans several runs of it (a run border's
            // box) finds them side by side.
            var textRuns = runs.Count;
            for (var index = 0; index < textRuns; index++)
            {
                if (runs[index].Properties.EmphasisMark != EmphasisMark.None &&
                    measurer.CharacterX(runs[index]) is { } characterX &&
                    EmphasisMarks.Draw(runs[index], characterX) is { } marks)
                {
                    runs.Add(marks);
                }
            }

            foreach (var run in line.Runs)
            {
                runs.AddRange(MapGuide(run, lineLeft + run.X));
            }

            return [.. runs];
        }

        // The phonetic guide over a run, ink only: the line's text is its base.
        IEnumerable<PlacedRun> MapGuide(LaidOutRun run, float left)
        {
            if (run.Guide is not { } guide)
            {
                return [];
            }

            var runs = new List<PlacedRun>(guide.Count);
            foreach (var piece in guide)
            {
                var placed = new PlacedRun(left + piece.X, piece.Width, piece.Text, piece.Properties, BaselineShift: run.BaselineShift + piece.BaselineShift, InkOnly: true, GlyphX: piece.GlyphX, Glyphs: piece.Glyphs);
                if (TextRelief.Applies(piece.Properties))
                {
                    runs.AddRange(TextRelief.Draw(placed));
                }
                else
                {
                    runs.Add(placed);
                }
            }

            FillBox.Lay(runs, measurer.FontBox);
            return runs;
        }

        // A built-up fraction drawn into its box: each level a line of its own, centred over the other on
        // its baseline (MathFractionLayout), and the bar between them as a rule the box's width.
        List<PlacedItem> ComposeFraction(LaidOutFraction fraction, float left, float baseline, float width)
        {
            var items = new List<PlacedItem>();
            PlaceLevel(fraction.Source.Numerator, fraction.NumeratorWidth, baseline - MathFractionLayout.NumeratorBaseline);
            PlaceLevel(fraction.Source.Denominator, fraction.DenominatorWidth, baseline + MathFractionLayout.DenominatorBaseline(fraction.Source.SizePoints));
            if (fraction.Source.HasBar)
            {
                var color = fraction.Source.Numerator.Concat(fraction.Source.Denominator).FirstOrDefault()?.Properties.ColorHex ?? "000000";
                items.Add(
                    new PlacedBorder(
                        left,
                        baseline - MathFractionLayout.BarTop + MathFractionLayout.BarThickness / 2,
                        width,
                        0,
                        new()
                        {
                            Top = new()
                            {
                                IsVisible = true,
                                WidthPoints = MathFractionLayout.BarThickness,
                                ColorHex = color
                            }
                        }));
            }

            return items;

            void PlaceLevel(IReadOnlyList<Run> level, float levelWidth, float levelBaseline)
            {
                if (level.Count == 0)
                {
                    return;
                }

                var x = left + (width - levelWidth) / 2;
                var runs = new List<PlacedRun>();
                foreach (var run in level)
                {
                    foreach (var (text, properties) in measurer.InFonts(run.Text, run.Properties))
                    {
                        var runWidth = measurer.TextWidthPoints(properties, text);
                        runs.Add(new(x, runWidth, text, properties, Glyphs: measurer.Glyphs(properties, text)));
                        x += runWidth;
                    }
                }

                var paragraph = new ParagraphElement
                {
                    Runs = level,
                    Properties = new()
                };
                items.Add(new PlacedLine(left + (width - levelWidth) / 2, levelBaseline, levelWidth, 0, levelBaseline, paragraph, 0, runs, []));
            }
        }

        // Projects a laid-out line's inline boxes (images and shape groups) to placed images: the line's
        // left edge plus each box's offset, with its bottom sitting on the text baseline. A shape-group box
        // carries its group through and leaves Data null; a chart's box is composed here, where the box
        // finally has a place on the page and the chart's labels can be laid out (PlaceChart).
        //
        // A picture says how far it draws, for its paragraph, its cell or its text box to cut it (CutPictures),
        // where a shape, a text box or a chart is drawn whole over the lines round it, in an exact line too. One
        // that VML holds nothing cuts (LaidOutImage.Uncut), and a turned one hangs from its line's top: the middle
        // of a 200 by 100pt one turned 30 degrees was 50pt under it in a line 30pt exactly and in one 250pt tall
        // for another picture (Word 16's PDF, 2026-12-25).
        PlacedImage[] MapImages(ParagraphElement paragraph, LaidOutLine line, float lineLeft, float baseline)
        {
            if (line.Images.Count == 0)
            {
                return [];
            }

            var images = new PlacedImage[line.Images.Count];
            for (var imageIndex = 0; imageIndex < line.Images.Count; imageIndex++)
            {
                var image = line.Images[imageIndex];

                // The layout box (extent + effectExtent) sits with its bottom on the baseline; the
                // picture draws inside it, offset by the left and top effect edges (ImageEffectExtent).
                var effectLeft = (float) (image.EffectExtent?.Left ?? 0) + (float) (image.ShapeGroup?.DrawOffsetXPoints ?? 0);
                var effectBottom = (float) (image.EffectExtent?.Bottom ?? 0) - (float) (image.ShapeGroup?.DrawOffsetYPoints ?? 0);
                var x = lineLeft + image.X + effectLeft;
                var y = baseline - image.Raised - effectBottom - image.Height;
                if (image.Uncut && image.RotationDegrees % 180 != 0)
                {
                    y = baseline - line.Ascent + (float) (image.EffectExtent?.Top ?? 0);
                }

                if (image.Fraction is { } fraction)
                {
                    images[imageIndex] = new(x, y, image.Width, image.Height, null, Composed: ComposeFraction(fraction, x, baseline, image.Width));
                    continue;
                }

                if (image.Chart is { } chart)
                {
                    images[imageIndex] = new(x, y, image.Width, image.Height, null, Composed: ComposeChart(chart, x, y, image.Width, image.Height));
                    continue;
                }

                if (image.ShapeGroup is {Members.Count: > 0} drawing)
                {
                    var room = TextBoxSize.Room(drawing, measurer);
                    images[imageIndex] = new(x, y, image.Width, image.Height, null, ShapeGroup: drawing, Composed: ComposeDrawing(drawing, x - room.Left, y - room.Top));
                    continue;
                }

                var picture = new PlacedImage(x, y, image.Width, image.Height, image.Data, image.RotationDegrees, image.FlipHorizontal, image.FlipVertical, image.ClipToEllipse, image.ClipSubpaths, Crop: image.Crop, ShapeGroup: image.ShapeGroup, Recolor: image.Recolor, Opacity: image.Opacity, Outline: image.Outline, Vector: image.Vector, Softening: image.Softening)
                {
                    ClipLayers = image.ClipLayers
                };
                var drawn = PlacePicture(Playing(picture, image.Metafile), image.Shadow);

                // One drawn past its box is in one of its own, and the line's is still where it stands
                var placed = drawn is [PlacedImage alone] && (alone.X, alone.Y, alone.Width, alone.Height) == (x, y, image.Width, image.Height)
                    ? alone
                    : new(x, y, image.Width, image.Height, null, Composed: drawn);
                images[imageIndex] = image is {ShapeGroup: null, Uncut: false}
                    ? placed with
                    {
                        Reach = PictureReach(image)
                    }
                    : placed;
            }

            return images;
        }

        // How far past its box a picture draws on each side: what of its outline is past it, the line round it, what a
        // blur spreads and its shadow, all turned as it is.
        static ImageEffectExtent PictureReach(LaidOutImage image)
        {
            var (width, height) = ((double) image.Width, (double) image.Height);
            var line = image.Outline is { } outline ? Math.Max(0, outline.PathOffset + outline.WidthPoints / 2) : 0;
            var (left, top, right, bottom) = (0d, 0d, 1d, 1d);
            foreach (var (x, y) in CutPictureLine.Reach(width, height, image.Outline, image.ClipSubpaths, image.ClipLayers).SelectMany(_ => _))
            {
                left = Math.Min(left, x);
                top = Math.Min(top, y);
                right = Math.Max(right, x);
                bottom = Math.Max(bottom, y);
            }

            var blur = image.Softening is {BlurSpreads: true} softening ? softening.BlurPoints : 0;
            var drawn = Seen((0, 0, width, height), line + blur);
            if (image.Shadow is { } shadow)
            {
                var cast = Seen(
                    shadow.Box(width, height, image.RotationDegrees, image.FlipHorizontal, image.FlipVertical),
                    line * Math.Max(shadow.ScaleX, shadow.ScaleY) + shadow.BlurPoints);
                drawn = (Math.Min(drawn.Left, cast.Left), Math.Min(drawn.Top, cast.Top), Math.Max(drawn.Right, cast.Right), Math.Max(drawn.Bottom, cast.Bottom));
            }

            return new(-drawn.Left, -drawn.Top, drawn.Right - width, drawn.Bottom - height);

            // The box about what the outline covers of a box, grown on every side and turned about the box's middle
            (double Left, double Top, double Right, double Bottom) Seen((double X, double Y, double Width, double Height) box, double grown)
            {
                var (sine, cosine) = Math.SinCos(image.RotationDegrees * Math.PI / 180);
                var (halfWidth, halfHeight) = (box.Width * (right - left) / 2 + grown, box.Height * (bottom - top) / 2 + grown);
                var across = Math.Abs(halfWidth * cosine) + Math.Abs(halfHeight * sine);
                var down = Math.Abs(halfWidth * sine) + Math.Abs(halfHeight * cosine);
                var asideX = ((left + right) / 2 - 0.5) * box.Width * (image.FlipHorizontal ? -1 : 1);
                var asideY = ((top + bottom) / 2 - 0.5) * box.Height * (image.FlipVertical ? -1 : 1);
                var middleX = box.X + box.Width / 2 + asideX * cosine - asideY * sine;
                var middleY = box.Y + box.Height / 2 + asideX * sine + asideY * cosine;
                return (middleX - across, middleY - down, middleX + across, middleY + down);
            }
        }

        // An image of which only what is inside a box is drawn.
        static PlacedImage Shown(PlacedImage image, float left, float top, float right, float bottom) =>
            image with
            {
                Composed =
                [
                    new PlacedClipGroup(left, top, Math.Max(0, right - left), Math.Max(0, bottom - top), image.Composed ?? [image])
                    {
                        CutsPicture = true
                    }
                ]
            };

        // An inline drawing some of whose members are placed as what floats is (InlineShapeGroup.Members), from
        // the top left of the box the file gives it: the shapes and the members in the order they are listed, as
        // Word paints them, and turned as one where the group is.
        List<PlacedItem> ComposeDrawing(InlineShapeGroup drawing, float x, float y)
        {
            var (width, height) = ((float) drawing.Box.Width, (float) drawing.Box.Height);
            var items = new List<PlacedItem>();
            var painted = 0;
            foreach (var member in drawing.Members)
            {
                PaintShapes(member.After);
                switch (member.Element)
                {
                    case FloatingShapeElement shape:
                        items.AddRange(ShapeItems(shape, x + (float) shape.HorizontalPositionPoints, y + (float) shape.VerticalPositionPoints, drawing.RotationDegrees));
                        break;
                    case FloatingImageElement picture:
                        items.AddRange(PlaceImageItems(picture, x + (float) picture.HorizontalPositionPoints, y + (float) picture.VerticalPositionPoints, drawing.RotationDegrees));
                        break;
                    case FloatingTextBoxElement declared:
                        var textBox = TextBoxSize.Of(declared, measurer);
                        var boxX = x + (float) textBox.HorizontalPositionPoints;
                        var boxY = y + (float) textBox.VerticalPositionPoints;
                        if (textBox.Chrome() is { } chrome)
                        {
                            items.AddRange(ShapeItems(chrome, boxX, boxY, drawing.RotationDegrees));
                        }

                        // Where compatibility mode 12 draws a drawing further in than the line keeps room for it,
                        // its text stays: Word-probed (2026-12-24, effect edges of 12pt and 18pt), a box's fill
                        // stood at 109.9, 119.5 against mode 15's 97.9, 101.5, and its text where that has it.
                        items.AddRange(TextBoxText(textBox, boxX - (float) drawing.DrawOffsetXPoints, boxY - (float) drawing.DrawOffsetYPoints));
                        break;
                }
            }

            PaintShapes(drawing.Shapes.Count);
            if (drawing.RotationDegrees == 0)
            {
                return items;
            }

            return
            [
                new PlacedRotatedGroup(
                    x + (float) (drawing.PivotX - 0.5) * width,
                    y + (float) (drawing.PivotY - 0.5) * height,
                    width,
                    height,
                    items,
                    drawing.RotationDegrees)
            ];

            void PaintShapes(int until)
            {
                if (until <= painted)
                {
                    return;
                }

                items.Add(
                    new PlacedImage(
                        x,
                        y,
                        width,
                        height,
                        null,
                        ShapeGroup: drawing with
                        {
                            Shapes = [.. drawing.Shapes.Skip(painted).Take(until - painted)],
                            Members = [],
                            RotationDegrees = 0
                        }));
                painted = until;
            }
        }
    }
}
