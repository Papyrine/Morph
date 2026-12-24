/// <summary>
/// The part of a document the HTML export writes under <see cref="HtmlExportOptions.Pages"/>: what
/// the layout puts on those pages. The document is laid out as the PDF and image exports lay it out,
/// so a page here is the page they draw, but only as far as the range's last page.
/// </summary>
/// <remarks>
/// The export reflows, so it cuts between blocks rather than between lines: a paragraph with a line
/// on a page of the range is written whole, a table is cut between its rows, and what has no place
/// on a page of its own (a break, or a float with no paragraph to anchor it) goes with the block
/// after it.
/// </remarks>
static class HtmlPageCut
{
    public static (IReadOnlyList<DocumentElement> Elements, PageSettings Settings) Select(ParsedDocument document, PageRange range, HtmlExportOptions options)
    {
        var laidOut = Layout(document, range, options);
        var elements = document.Elements;

        // The body element each paragraph, table and float of the layout belongs to.
        var owners = new Dictionary<object, int>(ReferenceEqualityComparer.Instance);
        for (var index = 0; index < elements.Count; index++)
        {
            Own(elements[index], index, owners);
        }

        // Whether each body element is on any page, and on a page of the range; and the rows of each
        // table on a page of the range, a repeated header row among them.
        var placed = new bool[elements.Count];
        var kept = new bool[elements.Count];
        var rows = new Dictionary<TableElement, SortedSet<int>>(ReferenceEqualityComparer.Instance);
        foreach (var page in laidOut.Pages)
        {
            Mark(page.Items, range.Contains(page.Number), elements, owners, placed, kept, rows);
        }

        // A float goes with the paragraph it is anchored to.
        for (var index = 0; index < elements.Count; index++)
        {
            if (Anchor(elements[index]) is { } anchor &&
                owners.TryGetValue(anchor, out var owner))
            {
                placed[index] = placed[owner];
                kept[index] = kept[owner];
            }
        }

        // What has no place of its own goes with the block after it, or, past the last block, with
        // that block. The layout stops once the range's last page is finished (Fragmenter.Layout's
        // lastPage), and what it did not reach is past the range.
        var reached = laidOut.StoppedAt ?? elements.Count;
        var next = reached > 0 ? Array.LastIndexOf(placed, true, reached - 1) : -1;
        for (var index = reached - 1; index >= 0; index--)
        {
            if (placed[index])
            {
                next = index;
            }
            else if (next >= 0)
            {
                kept[index] = kept[next];
            }
        }

        // The breaks before the first block of the range are where the range starts, so they are
        // not written; a section break among them starts the section the range opens in.
        var settings = document.PageSettings;
        var result = new List<DocumentElement>();
        for (var index = 0; index < elements.Count; index++)
        {
            var element = elements[index];
            if (!kept[index])
            {
                if (result.Count == 0 &&
                    element is SectionBreakElement {NewSectionSettings: { } dropped})
                {
                    settings = dropped;
                }

                continue;
            }

            if (result.Count == 0 &&
                element is PageBreakElement or ColumnBreakElement or SectionBreakElement)
            {
                if (element is SectionBreakElement {NewSectionSettings: { } opened})
                {
                    settings = opened;
                }

                continue;
            }

            result.Add(element is TableElement table && rows.TryGetValue(table, out var tableRows)
                ? Cut(table, tableRows)
                : element);
        }

        // The export shows the header its first page has: a range that starts past the first page
        // of its section starts on one of the section's other pages.
        if (settings.DifferentFirstPage &&
            !StartsSection(laidOut, range))
        {
            settings = settings with
            {
                DifferentFirstPage = false
            };
        }

        return (result, settings);
    }

    // Laid out up to the range's last page: what follows is cut anyway, and on a long document the
    // pages after it are most of the work.
    static LaidOutDocument Layout(ParsedDocument document, PageRange range, HtmlExportOptions options)
    {
        options.Cancellation.ThrowIfCancellationRequested();
        DefaultFontSettings.MarkRenderOccurred();
        using var fontResolver = LayoutFonts.CreateResolver(options.FontDirectory, options.FontFallback);
        var measurer = LayoutFonts.Measurer(fontResolver, DefaultFontSettings.FontWidthScale, document.Compatibility);
        var laidOut = new Fragmenter(measurer, document.Compatibility).Layout(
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
            lastPage: range.End,
            cancel: options.Cancellation);
        options.Cancellation.ThrowIfCancellationRequested();
        return laidOut;
    }

    // The element itself, and the paragraphs and tables in it that the layout places as their own:
    // a table's cells are placed on its rows, but a text box's or frame's content lines up on the page.
    static void Own(DocumentElement element, int index, Dictionary<object, int> owners)
    {
        owners.TryAdd(element, index);
        switch (element)
        {
            case FloatingTextBoxElement textBox:
                foreach (var nested in textBox.Content)
                {
                    Own(nested, index, owners);
                }

                break;
            case PositionedFrameElement frame:
                foreach (var nested in frame.Content)
                {
                    Own(nested, index, owners);
                }

                break;
        }
    }

    static void Mark(
        IReadOnlyList<PlacedItem> items,
        bool inRange,
        IReadOnlyList<DocumentElement> elements,
        Dictionary<object, int> owners,
        bool[] placed,
        bool[] kept,
        Dictionary<TableElement, SortedSet<int>> rows)
    {
        foreach (var item in items)
        {
            object? source = item switch
            {
                PlacedLine line => line.Paragraph,
                PlacedTableRow row => row.Table,
                PlacedShape shape => shape.Shape,
                PlacedImage {Shape: { } shape} => shape,
                _ => null
            };

            if (source != null &&
                owners.TryGetValue(source, out var owner))
            {
                placed[owner] = true;
                if (inRange)
                {
                    kept[owner] = true;
                    if (item is PlacedTableRow row &&
                        ReferenceEquals(elements[owner], row.Table))
                    {
                        if (!rows.TryGetValue(row.Table, out var indexes))
                        {
                            indexes = [];
                            rows[row.Table] = indexes;
                        }

                        indexes.Add(row.RowIndex);
                    }
                }
            }

            switch (item)
            {
                case PlacedRotatedGroup group:
                    Mark(group.Items, inRange, elements, owners, placed, kept, rows);
                    break;
                case PlacedClipGroup clip:
                    Mark(clip.Items, inRange, elements, owners, placed, kept, rows);
                    break;
                case PlacedScaledGroup scaled:
                    Mark(scaled.Items, inRange, elements, owners, placed, kept, rows);
                    break;
            }
        }
    }

    static ParagraphElement? Anchor(DocumentElement element) =>
        element switch
        {
            FloatingImageElement image => image.AnchorParagraph,
            FloatingShapeElement shape => shape.AnchorParagraph,
            FloatingTextBoxElement textBox => textBox.AnchorParagraph,
            FloatingChartElement chart => chart.AnchorParagraph,
            _ => null
        };

    // Whether the range's first page is the first page of its section, as page 1 is.
    static bool StartsSection(LaidOutDocument laidOut, PageRange range)
    {
        var first = Math.Max(range.Start, 1);
        if (first == 1 ||
            first > laidOut.Pages.Count)
        {
            return true;
        }

        return !ReferenceEquals(laidOut.Pages[first - 2].Settings, laidOut.Pages[first - 1].Settings);
    }

    // The table cut to the rows on the range's pages. A row whose row above was cut away starts the
    // merges it continued, so each such cell keeps its place in the row.
    static TableElement Cut(TableElement table, SortedSet<int> indexes)
    {
        if (indexes.Count == table.Rows.Count)
        {
            return table;
        }

        var rows = new List<TableRow>(indexes.Count);
        var previous = -1;
        foreach (var index in indexes)
        {
            var row = table.Rows[index];
            rows.Add(index == previous + 1 ? row : StartMerges(row));
            previous = index;
        }

        return new()
        {
            Rows = rows,
            Properties = table.Properties,
            NotPrinted = table.NotPrinted
        };
    }

    static TableRow StartMerges(TableRow row)
    {
        if (row.Cells.All(_ => _.Properties.VerticalMerge != VerticalMergeType.Continue))
        {
            return row;
        }

        // Every property of the row, as the cut keeps the row as it is but for its merges.
        return new()
        {
            Cells = [.. row.Cells.Select(StartMerge)],
            GridBefore = row.GridBefore,
            GridAfter = row.GridAfter,
            HeightPoints = row.HeightPoints,
            IsExactHeight = row.IsExactHeight,
            IsHeader = row.IsHeader,
            StartsPage = row.StartsPage,
            CannotSplit = row.CannotSplit,
            OverrideBorders = row.OverrideBorders,
            OverrideInsideHBorder = row.OverrideInsideHBorder,
            OverrideInsideVBorder = row.OverrideInsideVBorder,
            OverrideCellPadding = row.OverrideCellPadding
        };
    }

    // A cell continuing a merge from a row cut away starts it instead, holding what it holds.
    static TableCell StartMerge(TableCell cell)
    {
        if (cell.Properties.VerticalMerge != VerticalMergeType.Continue)
        {
            return cell;
        }

        return new()
        {
            Content = cell.Content,
            Floats = cell.Floats,
            FloatAnchorParagraphOrdinals = cell.FloatAnchorParagraphOrdinals,
            Properties = cell.Properties with
            {
                VerticalMerge = VerticalMergeType.Restart
            }
        };
    }
}
