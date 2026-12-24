/// <summary>
/// Where the document's paragraphs are on its pages, for editing them in place: which paragraph a
/// click on a page lands in, and the box its text is set in — the one an editor laid over it has to
/// fill. Read off the laid-out tree, as <see cref="SourceIndex"/> is, and for the same reason: the
/// layout engine measures for every converter and keeps nothing for the viewer's sake.
///
/// A paragraph is known by the ordinal of its <c>w:p</c> (<see cref="ParagraphElement.Source"/>). A
/// paragraph that runs over a page break, or a column's end, is a block on each side of it.
///
/// The engine keeps where each line starts and how wide its text is, not the measure it was set in,
/// so a block's box is worked out: its near edge from the lines themselves — exactly, for text that
/// starts at it — and its far edge from what the lines stand in, a table cell or the page's margins.
/// Inside anything else, a text box for one, the lines are all there is to go by.
/// </summary>
sealed class EditMap
{
    // A cell's padding when its lines cannot say: Word's default, 0.075 inch.
    const float cellPadding = 5.4f;

    // The least room a block is given to type in, where only its lines say how wide it is.
    const float leastWidth = 144;

    List<EditBlock>[] pages;
    Dictionary<int, List<EditBlock>> byParagraph = [];
    Dictionary<int, RunProperties> formats = [];
    Dictionary<(int Run, int Start), Run> pictures = [];
    Dictionary<int, string> links = [];

    // How much room each run's text took where it was drawn, and how many characters of it.
    Dictionary<int, (float Width, int Characters)> drawn = [];

    EditMap(int pageCount) =>
        pages = Enumerable.Range(0, pageCount).Select(_ => new List<EditBlock>()).ToArray();

    public static EditMap Empty { get; } = new(0);

    /// <summary>
    /// The map of a laid-out document, read in turns with the browser a page at a time.
    /// <paramref name="paragraphOf"/> names the paragraph a run of the main part belongs to, for the
    /// paragraphs the layout made copies of; <paramref name="body"/> holds the paragraphs that stand in
    /// the page's own columns.
    /// </summary>
    public static async Task<EditMap> BuildAsync(LaidOutDocument document, SourceIndex? sources, Func<int, int?> paragraphOf, IReadOnlySet<int> body, Pacer pacer)
    {
        var pages = document.Pages;
        var map = new EditMap(pages.Count);
        for (var index = 0; index < pages.Count; index++)
        {
            var page = pages[index];
            var walk = new Walk(map, sources, index, page, paragraphOf, body);
            walk.Items(page.Items, null);
            walk.Close();
            await pacer.StepAsync();
        }

        return map;
    }

    /// <summary>A paragraph's blocks, in page order; empty for a paragraph that is on no page.</summary>
    public IReadOnlyList<EditBlock> Blocks(int paragraph)
    {
        if (byParagraph.TryGetValue(paragraph, out var blocks))
        {
            return blocks;
        }

        return [];
    }

    /// <summary>How a run of the main part is formatted, as it was drawn; null for one that was not.</summary>
    public RunProperties? Format(int run) =>
        formats.GetValueOrDefault(run);

    /// <summary>The address of the link a run of the main part is the text of, as it was drawn; null for none.</summary>
    public string? Link(int run) =>
        links.GetValueOrDefault(run);

    /// <summary>The picture drawn in the line at a place of a run, as the layout drew it; null for none.</summary>
    public Run? Picture(int run, int start) =>
        pictures.GetValueOrDefault((run, start));

    /// <summary>
    /// The room a character of a run took on average where it was drawn, in points; null when the
    /// run's text cannot be told apart from its neighbours' on the page. A face standing in for the
    /// document's own is set to the width of the one it stands in for, and a run can be spaced out
    /// besides, so this is not what the face would give left to itself — and an editor that set the
    /// text as the face gives would break its lines somewhere else.
    /// </summary>
    public float? Advance(int run)
    {
        if (drawn.TryGetValue(run, out var measure) &&
            measure.Characters > 0)
        {
            return measure.Width / measure.Characters;
        }

        return null;
    }

    /// <summary>
    /// The block a point of a page is in: the smallest whose box holds it, so a paragraph in a cell
    /// is found rather than whatever the cell stands in.
    /// </summary>
    public EditBlock? At(int page, double x, double y)
    {
        if (page < 0 ||
            page >= pages.Length)
        {
            return null;
        }

        EditBlock? found = null;
        foreach (var block in pages[page])
        {
            if (x < block.Left ||
                x > block.Right ||
                y < block.Top ||
                y > block.Bottom)
            {
                continue;
            }

            if (found == null ||
                block.Width * block.Height < found.Width * found.Height)
            {
                found = block;
            }
        }

        return found;
    }

    /// <summary>
    /// The block nearest a point of a page that is in none, of those <paramref name="accept"/> takes: as
    /// Word puts the caret on the nearest line of a click on blank paper — below the last paragraph, in
    /// the gap a paragraph's spacing leaves. A block across whose width the point stands comes first,
    /// so a click under a column's last line is that column's, then the one nearest up or down.
    /// </summary>
    public EditBlock? Nearest(int page, double x, double y, Func<EditBlock, bool> accept)
    {
        if (page < 0 ||
            page >= pages.Length)
        {
            return null;
        }

        EditBlock? found = null;
        (bool Across, double Distance) best = default;
        foreach (var block in pages[page])
        {
            if (!accept(block))
            {
                continue;
            }

            var across = x >= block.Left && x <= block.Right;
            var down = y < block.Top ? block.Top - y : y > block.Bottom ? y - block.Bottom : 0;
            var aside = x < block.Left ? block.Left - x : x > block.Right ? x - block.Right : 0;
            var distance = across ? down : Math.Sqrt(down * down + aside * aside);
            if (found == null ||
                across && !best.Across ||
                across == best.Across && distance < best.Distance)
            {
                found = block;
                best = (across, distance);
            }
        }

        return found;
    }

    /// <summary>
    /// Every line of every paragraph, five numbers each — page, left, top, right, bottom, in points —
    /// each as wide as its paragraph's box (a cell's, in a table) rather than its text. What Up and Down
    /// out of the paragraph being typed choose among (morph-viewer.js, setLines): the pages' text layer
    /// has no line for an empty paragraph or an empty cell, so those could not be reached by them.
    /// </summary>
    public double[] LineBoxes()
    {
        var numbers = new List<double>();
        for (var page = 0; page < pages.Length; page++)
        {
            foreach (var block in pages[page])
            {
                foreach (var line in block.Lines)
                {
                    numbers.Add(page);
                    numbers.Add(Math.Round(block.Left, 2));
                    numbers.Add(Math.Round(line.Y, 2));
                    numbers.Add(Math.Round(block.Right, 2));
                    numbers.Add(Math.Round(line.Y + line.Height, 2));
                }
            }
        }

        return [.. numbers];
    }

    void Add(EditBlock block)
    {
        pages[block.Page].Add(block);
        if (!byParagraph.TryGetValue(block.Paragraph, out var blocks))
        {
            byParagraph[block.Paragraph] = blocks = [];
        }

        blocks.Add(block);
    }

    // The page's own settings are the section it starts in; a paragraph below a continuous break that
    // changed the columns stands in that break's columns (LaidOutPage.ColumnsAt).
    sealed class Walk(EditMap map, SourceIndex? sources, int page, LaidOutPage laidOut, Func<int, int?> paragraphOf, IReadOnlySet<int> body)
    {
        // The block being gathered: lines of one paragraph that follow one another in one container.
        int paragraph = -1;
        PlacedCell? container;
        List<PlacedLine> lines = [];

        public void Items(IReadOnlyList<PlacedItem> items, PlacedCell? cell)
        {
            foreach (var item in items)
            {
                switch (item)
                {
                    case PlacedLine line:
                        Line(line, cell);
                        break;
                    case PlacedTableRow row:
                        Close();
                        foreach (var inner in row.Cells)
                        {
                            Items(inner.Floats, null);
                            Close();
                            Items(inner.Content, inner);
                            Close();
                        }

                        break;
                    case PlacedClipGroup clip:
                        // A text box that cuts its text off: what it shows stands where its items say.
                        Items(clip.Items, cell);
                        break;
                    default:
                        // A rotated group's lines are turned with it, and an editor laid over them
                        // would not be: they are read, but not edited in place.
                        Close();
                        break;
                }
            }
        }

        void Line(PlacedLine line, PlacedCell? cell)
        {
            foreach (var run in line.Paragraph.Runs)
            {
                if (run.Source is not { } source)
                {
                    continue;
                }

                if (run.InlineImageData != null)
                {
                    map.pictures.TryAdd((source.Run, source.Start), run);
                    continue;
                }

                if (!source.Atomic)
                {
                    map.formats.TryAdd(source.Run, run.Properties);
                }

                if (run.HyperlinkUrl is { } address)
                {
                    map.links.TryAdd(source.Run, address);
                }
            }

            Measure(line);

            if (Paragraph(line.Paragraph) is not { } ordinal)
            {
                Close();
                return;
            }

            if (ordinal != paragraph ||
                !ReferenceEquals(cell, container) ||
                (lines.Count > 0 &&
                 line.Y < lines[^1].Y))
            {
                Close();
                paragraph = ordinal;
                container = cell;
            }

            lines.Add(line);
        }

        // A placed run says how wide the text of the runs it was drawn from was set. The layout draws
        // neighbouring runs of one formatting as one, so a placed run's width is shared out among
        // them by how much of its text each gave: alike as they are, their characters were set
        // alike. A justified line is left out — its spaces are as wide as the line needed.
        void Measure(PlacedLine line)
        {
            if (sources == null ||
                line.Paragraph.Properties.Alignment == TextAlignment.Justify)
            {
                return;
            }

            for (var index = 0; index < line.Runs.Count; index++)
            {
                var run = line.Runs[index];
                if (run.Text.Length == 0 ||
                    run.InkOnly ||
                    sources.Pieces(line, index) is not { } pieces)
                {
                    continue;
                }

                foreach (var piece in pieces)
                {
                    if (piece.Source.Atomic)
                    {
                        continue;
                    }

                    var measure = map.drawn.GetValueOrDefault(piece.Source.Run);
                    map.drawn[piece.Source.Run] = (
                        measure.Width + run.Width * piece.Length / run.Text.Length,
                        measure.Characters + piece.Length);
                }
            }
        }

        int? Paragraph(ParagraphElement element)
        {
            if (element.Source is { } ordinal)
            {
                return ordinal;
            }

            foreach (var run in element.Runs)
            {
                if (run.Source is { } source)
                {
                    return paragraphOf(source.Run);
                }
            }

            return null;
        }

        public void Close()
        {
            if (lines.Count > 0)
            {
                map.Add(Block());
            }

            lines.Clear();
            paragraph = -1;
            container = null;
        }

        EditBlock Block()
        {
            var element = lines[0].Paragraph;
            var properties = element.Properties;
            var starts = lines[0].LineIndex == 0;
            var indent = (float) (properties.FirstLineIndentPoints - properties.HangingIndentPoints);

            // An edge the lines themselves give exactly: the near one for text that starts at it —
            // from any line but a paragraph's first, which its indent sets in or out — and the far
            // one for text that ends at it.
            float? near = null;
            float? far = null;
            if (properties.Alignment is TextAlignment.Left or TextAlignment.Justify)
            {
                var rest = lines.Skip(starts ? 1 : 0).ToList();
                if (rest.Count == 0)
                {
                    near = lines[0].X - indent;
                }
                else
                {
                    near = rest.Min(_ => _.X);
                    if (starts)
                    {
                        indent = lines[0].X - near.Value;
                    }
                }
            }
            else if (properties.Alignment == TextAlignment.Right)
            {
                far = lines.Max(_ => _.X + _.Width);
            }

            if (!starts)
            {
                indent = 0;
            }

            var (left, right) = Measure(near, far, (float) properties.LeftIndentPoints, (float) properties.RightIndentPoints, laidOut.ColumnsAt(lines[0].Y));

            // Whatever was worked out, the box holds the lines it is the box of.
            left = Math.Min(left, lines.Min(Start));
            right = Math.Max(right, lines.Max(_ => _.X + _.Width));
            return new(paragraph, page, element, lines.ToArray())
            {
                Left = left,
                Right = right,
                Top = lines[0].Y,
                Bottom = lines[^1].Y + lines[^1].Height,
                Indent = indent,
                InCell = container != null,
                CellWidth = container?.Width,
                Fill = properties.BackgroundColorHex ?? container?.BackgroundColorHex ?? laidOut.Settings.BackgroundColorHex
            };

            // Where a line would start were it not the paragraph's first.
            float Start(PlacedLine line)
            {
                if (line.LineIndex == 0)
                {
                    return line.X - indent;
                }

                return line.X;
            }
        }

        // The edges of the measure the paragraph is set in; `settings` are those whose columns it stands in.
        (float Left, float Right) Measure(float? near, float? far, float leftIndent, float rightIndent, PageSettings settings)
        {
            if (container is { } cell)
            {
                if (Strip(cell) is { } strip)
                {
                    return (strip.Left + leftIndent, strip.Right - rightIndent);
                }

                // A cell pads both sides alike, and an edge the lines give says by how much.
                var padding = cellPadding;
                if (near is { } start)
                {
                    padding = Math.Max(start - leftIndent - cell.X, 0);
                }
                else if (far is { } end)
                {
                    padding = Math.Max(cell.X + cell.Width - rightIndent - end, 0);
                }

                return (near ?? cell.X + padding + leftIndent, far ?? cell.X + cell.Width - padding - rightIndent);
            }

            if (body.Contains(paragraph))
            {
                var width = settings.ColumnCount > 1 ? (float) settings.ColumnWidth : (float) settings.ContentWidth;
                if (near is { } start)
                {
                    // Text that starts beside a float still ends where its column does
                    var measured = start - leftIndent + width - rightIndent;
                    var margin = settings.ColumnCount > 1 ? float.MaxValue : (float) settings.MarginLeft + width - rightIndent;
                    return (start, Math.Min(measured, margin));
                }

                if (far is { } end)
                {
                    return (end + rightIndent - width + leftIndent, end);
                }

                if (settings.ColumnCount <= 1)
                {
                    var margin = (float) settings.MarginLeft;
                    return (margin + leftIndent, margin + width - rightIndent);
                }
            }

            // In a text box, or a column that cannot be told from its neighbours: only the lines
            // say where the text is, and they say nothing of the room there was beside it.
            var first = near ?? lines.Min(_ => _.X);
            var last = far ?? lines.Max(_ => _.X + _.Width);
            if (far == null)
            {
                return (first, Math.Max(last, first + leastWidth));
            }

            return (Math.Min(first, last - leastWidth), last);
        }

        // The strip beside a floating table that the paragraph was set in, when its first line stands
        // beside one: the room between the table's box and the cell's padded edge, found as the layout
        // found it (CellFloatWrap). Read as padding, the line's start beside the table mirrored that
        // offset onto the cell's far side, and the box ended at the paragraph's widest line. The cell's
        // padding is read off the table, which stands its tblpX from the padded left edge.
        (float Left, float Right)? Strip(PlacedCell cell)
        {
            CellFloatWrap? wrap = null;
            float? contentLeft = null;
            foreach (var table in cell.Content.OfType<PlacedTableRow>().Where(_ => CellFloatWrap.Wraps(_.Table)).GroupBy(_ => _.Table))
            {
                var first = table.First();
                var top = table.Min(_ => _.Y);
                (wrap ??= new()).Add(first.Table, first.X, top, first.Width, table.Max(_ => _.Y + _.Height) - top);
                contentLeft ??= first.X - (float) first.Table.Properties.FloatingXOffsetPoints;
            }

            if (wrap == null ||
                contentLeft is not { } start)
            {
                return null;
            }

            var padding = Math.Max(start - cell.X, 0);
            var line = lines[0];
            var (_, stripLeft, stripWidth, constrained) = wrap.Place(line.Y, line.Y, line.Height, cell.X + padding, cell.X + cell.Width - padding);
            if (!constrained)
            {
                return null;
            }

            return (stripLeft, stripLeft + stripWidth);
        }
    }
}
