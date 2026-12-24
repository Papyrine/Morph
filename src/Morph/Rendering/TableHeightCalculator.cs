/// <summary>
/// Shared table row/cell height computation. Backend-agnostic: paragraph layout
/// is delegated to <see cref="IParagraphMeasurer"/>.
/// </summary>
static class TableHeightCalculator
{
    /// <summary>
    /// The width a line is laid out against when it must not wrap. Far past any real page, but well
    /// short of <see cref="float.MaxValue"/> so the measurer's own arithmetic on it stays finite.
    /// </summary>
    internal const float UnboundedWidth = float.MaxValue / 4;

    /// <summary>
    /// Computes the final height of every row in <paramref name="table"/>, accounting for
    /// non-merged cells, explicit row heights (atLeast vs exact), and vertically merged content
    /// overflow.
    /// </summary>
    public static float[] CalculateRowHeights(
        TableElement table,
        float[] colWidths,
        IParagraphMeasurer measurer,
        bool addInteriorBorders = false)
    {
        var heights = new float[table.Rows.Count];
        foreach (var _ in RowHeightSteps(table, colWidths, measurer, heights, addInteriorBorders))
        {
        }

        return heights;
    }

    /// <summary>
    /// <see cref="CalculateRowHeights"/> as steps, for a caller that can leave the work between them: one
    /// after each row whose content is measured. <paramref name="heights"/>, an element to a row, holds
    /// the answer once the last has been taken, and nothing of use before.
    /// </summary>
    public static IEnumerable<int> RowHeightSteps(
        TableElement table,
        float[] colWidths,
        IParagraphMeasurer measurer,
        float[] heights,
        bool addInteriorBorders)
    {
        var colCount = colWidths.Length;

        // First pass: each row by itself, its merged cells left out.
        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            heights[rowIndex] = OwnRowHeight(table, rowIndex, colWidths, measurer);
            yield return rowIndex;
        }

        // Second pass: distribute vMerge-Restart cell content across spanned rows.
        // Runs after explicit heights so vMerge can expand rows when content overflows.
        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            var gridColIndex = row.GridBefore;

            for (var cellIndex = 0; cellIndex < row.Cells.Count && gridColIndex < colCount; cellIndex++)
            {
                var cell = row.Cells[cellIndex];
                var span = cell.Properties.GridSpan;

                if (cell.Properties.VerticalMerge == VerticalMergeType.Restart)
                {
                    var rowSpan = TableLayout.CalculateVerticalMergeRowSpan(table, rowIndex, gridColIndex);

                    float cellWidth = 0;
                    for (var i = 0; i < span && gridColIndex + i < colCount; i++)
                    {
                        cellWidth += colWidths[gridColIndex + i];
                    }

                    // Its bottom margin is its last row's (TableLayout.MergePadding).
                    var contentHeight = MeasureCellHeight(cell, cellWidth, table.Properties, measurer, row, table.Rows[Math.Min(rowIndex + rowSpan, table.Rows.Count) - 1]);

                    // The merged box runs straight across the edges between its rows, so the room the third
                    // pass reserves for each of them holds the merged content too. resumes/05's section
                    // headings are two-row merges beside a rule that closes the first row: Word's heading
                    // box is 33.03pt across that 1.5pt rule, and leaving the rule out of the span grew each
                    // second row by its width (Word's 19.2pt rows read 20.6).
                    float currentTotalHeight = 0;
                    for (var r = rowIndex; r < rowIndex + rowSpan && r < table.Rows.Count; r++)
                    {
                        currentTotalHeight += heights[r];
                        if (addInteriorBorders && r > rowIndex && !IsPinnedExact(table.Rows[r]))
                        {
                            currentTotalHeight += TopEdgeReserve(table, colCount, r);
                        }
                    }

                    // The overflow lands in the LAST spanned row, not spread across the span. XPS-read on
                    // _probe_vmerge (a 14-line cell merged down three one-line rows): Word keeps the first
                    // two rows at their own 15pt and grows the third to 174.7, and with atLeast floors of
                    // 30 and 45 on the first two the third takes 129.1 - the floors hold, the remainder
                    // still goes last. Spreading it evenly put newsletters/09 rows 4-6 each 30pt below
                    // Word and its page-1 footer rows off the page.
                    // A last row pinned at an exact height keeps it, and the merged content is clipped as any
                    // in an exact row is: modern-corporate-green-standard-invoice's 50pt "INVOICE" merges two
                    // custom-height rows (30 and 20.1pt), and growing the second stood every row under it
                    // 7px below Excel's print.
                    var last = Math.Min(rowIndex + rowSpan, table.Rows.Count) - 1;
                    if (contentHeight > currentTotalHeight &&
                        !IsPinnedExact(table.Rows[last]))
                    {
                        heights[last] += contentHeight - currentTotalHeight;
                    }
                }

                gridColIndex += span;
            }

            yield return rowIndex;
        }

        // Third pass: border-collapse height. Word grows the table box by every collapsed horizontal
        // edge — the outer top of the first row and the outer bottom of the last row always, and (when
        // <paramref name="addInteriorBorders"/> is set) each interior edge between two rows. Word draws
        // each edge on the boundary and insets the content below it, so a table of N rows accrues its
        // outer top + outer bottom + the N-1 interior edges. Measured on header_row_repeat/01 (Word
        // XPS): a 0.5pt insideH adds ~0.5pt of row-to-row pitch, which across 60 single-line rows is a
        // whole extra row per page the engine would otherwise fit that Word does not (25 vs 24),
        // shifting every continuation page. Each interior edge equals the row-below's resolved top
        // border (the collapsed insideH), so HorizontalBorderWidth(top: true) reads it directly.
        //
        // The FULL edge width is Word's law, probed directly (2026-08-04, single-column tables of
        // identical 12pt rows varying only the border): insideH of 0.5 / 2.25 / 4.5 / 6pt each grew the
        // row-to-row pitch by the full width, per-cell authored top/bottom borders behaved identically to
        // insideH, and the content ink starts a full border-width lower in bordered rows — Word draws the
        // edge at the boundary and insets the row-below's content under it. The same probe settled the
        // resumes/01 spacer rows (2.25pt rules over empty atLeast rows): Word's spacer row is the empty
        // mark line + the full edge (13.97 + 2.25 = 16.22pt), which is what this pass computes.
        //
        // Interior edges are OPT-IN; the layout engine insets content under the top border and asks
        // for them. They do not collapse to nothing: a 1-row table has no interior edge, and the XPS
        // of taller ones shows each adding its width.
        // An exact row (w:hRule="exact") is exempt from all of it. ECMA-376 §17.4.81 makes that height
        // the row's height verbatim, and Word honours it against borders as it does against overflowing
        // content — it draws the edge and clips rather than growing the row. business/05's letterhead is
        // three exact rows (22.3 + 25.9 + 66.2pt) under a bordered layout table: Word starts the
        // "Memorandum" heading at exactly margin + 114.4pt, while growing those rows by their outer top,
        // outer bottom and two interior edges put every line on the page ~3pt low.
        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            heights[rowIndex] = WithEdges(table, colCount, rowIndex, heights[rowIndex], addInteriorBorders);
        }
    }

    /// <summary>
    /// A row's height by itself: its unmerged cells' content, or its declared <c>w:trHeight</c>. What a
    /// vertical merge ending in it adds, and the row's edges (<see cref="WithEdges"/>), come on top.
    /// </summary>
    internal static float OwnRowHeight(TableElement table, int rowIndex, float[] colWidths, IParagraphMeasurer measurer)
    {
        var colCount = colWidths.Length;
        var row = table.Rows[rowIndex];
        // Row height comes from the measured content; MeasureCellHeight already floors each
        // cell at its (possibly empty) paragraph's line height, so no artificial row minimum is
        // needed. A blanket 20pt floor inflated short rows — e.g. the thin coloured spacer rows
        // in header banner tables (content ~3-6pt) ballooned to 20pt each. Rows WITH an explicit
        // w:trHeight are applied verbatim below.
        float maxHeight = 0;

        var gridColIndex = row.GridBefore;
        for (var cellIndex = 0; cellIndex < row.Cells.Count && gridColIndex < colCount; cellIndex++)
        {
            var cell = row.Cells[cellIndex];
            var span = cell.Properties.GridSpan;

            // Skip cells that are part of a vertical merge — handled by RowHeightSteps.
            if (cell.Properties.VerticalMerge is VerticalMergeType.Continue or VerticalMergeType.Restart)
            {
                gridColIndex += span;
                continue;
            }

            // Sum column widths for horizontally merged cells.
            float cellWidth = 0;
            for (var i = 0; i < span && gridColIndex + i < colCount; i++)
            {
                cellWidth += colWidths[gridColIndex + i];
            }

            // Detached-border geometry loses the horizontal insets from the content measure —
            // see TableLayout.CellSpacingInsets for the Word-probed gap law.
            cellWidth -= (float) TableLayout.CellSpacingInsets(
                table.Properties, gridColIndex, span, colCount).Horizontal;

            var cellHeight = MeasureCellHeight(cell, cellWidth, table.Properties, measurer, row);
            maxHeight = Math.Max(maxHeight, cellHeight);

            gridColIndex += span;
        }

        // w:tblCellSpacing expands the row slot by the top and bottom insets — the cell box keeps
        // its content size while the gaps land above and below it. The first and last rows carry
        // one extra inset each: the table FRAME sits a further gap outside the outermost cell
        // rules (_probe_cellspacing at 2/6/12pt: frame-to-cell reads 11/27/52px at 150 DPI,
        // 2 × spacing plus the rules' half-widths, while cell-to-cell is the two adjacent insets
        // meeting). Each inset is the spacing plus the rule's own width — see
        // TableLayout.CellSpacingInsets for the reading that put the width in.
        var height = maxHeight;
        if (table.Properties.CellSpacingPoints > 0)
        {
            var frame = table.Properties.DefaultBorders;
            height = maxHeight + (float) (TableLayout.CellInset(table.Properties, frame?.Top) + TableLayout.CellInset(table.Properties, frame?.Bottom));
            if (rowIndex == 0)
            {
                height += (float) TableLayout.SpacingInset(table.Properties, frame?.Top);
            }

            if (rowIndex == table.Rows.Count - 1)
            {
                height += (float) TableLayout.SpacingInset(table.Properties, frame?.Bottom);
            }
        }

        // Explicit row heights (w:trHeight). "exact" (w:hRule="exact") pins the row
        // to that height verbatim; every other rule ("atLeast", or the omitted default) treats it as a
        // FLOOR — the row still grows to fit its content, per Word, even on a vMerge letterhead grid
        // whose rows all carry an explicit height: business-plans/08 has a cell whose 1-inch w:tcMar
        // top margin dwarfs a 342-twip trHeight, and pinning it lands its "Prepared for:" heading on
        // the contact block.
        //
        // The declared value is not the row's box: an atLeast floor is the content box with the row's
        // top and bottom margins outside it, and an exact height holds the top margin with the bottom
        // one added (TableLayout.DeclaredRowHeight carries the probe).
        if (TableLayout.DeclaredRowHeight(row, table.Properties) is not { } declaredHeight)
        {
            return height;
        }

        return row.IsExactHeight
            ? declaredHeight
            : Math.Max(height, declaredHeight);
    }

    /// <summary>
    /// A row's height with the horizontal edges it reserves: the table's outer top on the first row and
    /// outer bottom on the last, and with <paramref name="addInteriorBorders"/> the edge above any other.
    /// </summary>
    internal static float WithEdges(TableElement table, int colCount, int rowIndex, float height, bool addInteriorBorders)
    {
        if (IsPinnedExact(table.Rows[rowIndex]))
        {
            return height;
        }

        if (rowIndex == 0)
        {
            height += TopEdgeReserve(table, colCount, rowIndex);
        }

        if (rowIndex == table.Rows.Count - 1)
        {
            height += HorizontalBorderWidth(table, colCount, rowIndex, top: false);
        }

        if (addInteriorBorders &&
            rowIndex > 0)
        {
            height += TopEdgeReserve(table, colCount, rowIndex);
        }

        return height;
    }

    // A row whose w:trHeight carries w:hRule="exact": its height is that value verbatim, so neither
    // content nor a collapsed border edge may grow it.
    internal static bool IsPinnedExact(TableRow row) =>
        row is
        {
            HeightPoints: not null,
            IsExactHeight: true
        };

    /// <summary>
    /// Widest visible top (or bottom) border across the cells of one row, in points. For the first
    /// row's top and the last row's bottom this is the table's outer horizontal edge; for any interior
    /// row's top it is the collapsed edge shared with the row above (the resolved insideH). Used to
    /// grow rows by the border width their content is inset by.
    /// </summary>
    /// <summary>
    /// What the horizontal edge above (<paramref name="top"/>) or below a row charges the flow, in
    /// points: the widest DECLARED stack among the row's cells on that side (<see cref="BorderStroke.Extent"/>,
    /// so a 3pt `double` charges its 9pt — the same reserve law as a paragraph edge, XPS-read on
    /// <c>_probe_cellfam</c>) and, for the edge above a row that is not the first, the wider of that and
    /// the row above's bottom edges. Word reserves a shared line whichever row declares it
    /// (<c>_probe_cellmix</c>: a 6pt bottom on the first row alone, or a 6pt top on the second alone,
    /// both open the same 6pt between the rows, and 3pt against 12pt opens 12pt), so a header row's
    /// per-cell bottom rule costs the row under it its height even though that row resolves no top
    /// edge of its own.
    /// </summary>
    internal static float HorizontalBorderWidth(TableElement table, int colCount, int rowIndex, bool top)
    {
        // A detached cell drawing a rule of its own has it in its insets (TableLayout.CellInset):
        // _probe_htmlrows2's 1 CSS px rules stand rows the two rules apart, and charging the rule
        // here as well stood every row 0.6pt taller than Word's.
        if (table.Properties is {CellSpacingPoints: > 0, DetachedCellRule: not null})
        {
            return 0;
        }

        // A sheet's edges lie along its gridlines and reserve nothing: Excel sets a cell's text where
        // it would stand unruled and grows an auto-height row to its lines alone
        // (business-plan-checklist's two-line rows are 51px under a rule as without one).
        // A slide table's lie over its cells' edges (TableProperties.IsSlideTable).
        if (table.Properties.IsSheetGrid ||
            table.Properties.IsSlideTable)
        {
            return 0;
        }

        var width = RowEdgeWidth(table, colCount, rowIndex, top);
        if (top && rowIndex > 0)
        {
            width = Math.Max(width, RowEdgeWidth(table, colCount, rowIndex - 1, top: false));
        }

        return width;
    }

    /// <summary>
    /// How far the edge above a row pushes its content below the row's top margin, in points. Word
    /// sets the row's content at the LARGEST of each cell's own top margin plus its own top edge, and
    /// of the row above's bottom edge (XPS-read on <c>_probe_edgemar</c> at 6/12pt edges against
    /// 4/10pt margins): a cell declaring both stacks them (6 + 4 = 10), but a margin on one cell and
    /// an edge on another, or under the row above's bottom edge, give the larger of the two (6 and 4
    /// give 6, 6 and 10 give 10). resumes/05's sidebar cells carry 3.6pt margins beside the
    /// right-hand cells' 1.5pt rules, so its rows are 3.6pt in, not 5.1. A detached table
    /// (<c>w:tblCellSpacing</c>) keeps the whole edge, since each of its cells is a box of its own.
    /// </summary>
    internal static float TopEdgeReserve(TableElement table, int colCount, int rowIndex)
    {
        var edge = HorizontalBorderWidth(table, colCount, rowIndex, top: true);
        if (edge == 0 || table.Properties.CellSpacingPoints > 0)
        {
            return edge;
        }

        var row = table.Rows[rowIndex];
        var rowMargin = (float) TableLayout.RowVerticalPadding(row, table.Properties).Top;
        var inset = rowIndex > 0 ? Math.Max(rowMargin, RowEdgeWidth(table, colCount, rowIndex - 1, top: false)) : rowMargin;
        var gridColIndex = row.GridBefore;
        for (var cellIndex = 0; cellIndex < row.Cells.Count && gridColIndex < colCount; cellIndex++)
        {
            var properties = row.Cells[cellIndex].Properties;
            var borders = TableLayout.ResolveCellBorders(properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);
            var ownEdge = borders?.Top is {IsVisible: true} top ? (float) BorderStroke.Extent(top.Style, top.WidthPoints, BorderStroke.Scope.Cell) : 0f;
            inset = Math.Max(inset, (float) TableLayout.OwnPadding(properties, table.Properties, row).Top + ownEdge);
            gridColIndex += properties.GridSpan;
        }

        return inset - rowMargin;
    }

    static float RowEdgeWidth(TableElement table, int colCount, int rowIndex, bool top)
    {
        var row = table.Rows[rowIndex];
        var width = 0f;
        var gridColIndex = row.GridBefore;
        for (var cellIndex = 0; cellIndex < row.Cells.Count && gridColIndex < colCount; cellIndex++)
        {
            var cell = row.Cells[cellIndex];
            var borders = TableLayout.ResolveCellBorders(cell.Properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);
            var edge = top ? borders?.Top : borders?.Bottom;
            if (edge is {IsVisible: true})
            {
                width = Math.Max(width, (float) BorderStroke.Extent(edge.Style, edge.WidthPoints, BorderStroke.Scope.Cell));
            }

            gridColIndex += cell.Properties.GridSpan;
        }

        return width;
    }

    /// <summary>
    /// Measures the natural height of <paramref name="cell"/> at the given width, including
    /// padding, margin, paragraph spacing-collapse rules, and bullet indent. Routes
    /// non-LeftToRight cells to <see cref="MeasureVerticalCellHeight"/>.
    /// </summary>
    public static float MeasureCellHeight(
        TableCell cell,
        float cellWidth,
        TableProperties tableProps,
        IParagraphMeasurer measurer,
        TableRow? row = null,
        TableRow? mergeLastRow = null)
    {
        var padding = row != null && mergeLastRow != null
            ? TableLayout.MergePadding(cell.Properties, tableProps, row, mergeLastRow)
            : TableLayout.GetEffectivePadding(cell.Properties, tableProps, row);
        var margin = TableLayout.GetEffectiveMargin(cell.Properties, tableProps);

        if (cell.Properties.TextDirection != CellTextDirection.LeftToRight)
        {
            return MeasureVerticalCellHeight(cell, padding, margin, measurer);
        }

        // A single-line cell is measured unbounded, so the row is sized to one line whatever the
        // text's natural width — matching the placement, which lays the same line out past the
        // cell's edge rather than breaking it.
        var contentWidth = cell.Properties.SingleLine
            ? UnboundedWidth
            : cellWidth - (float) (padding.Horizontal + margin.Horizontal);
        var height = (float) (padding.Vertical + margin.Vertical);

        // w:hideMark: when the cell's only content is an empty end-of-cell paragraph mark,
        // suppress its height contribution so the cell can collapse below one line of text.
        if (cell.Properties.HideMark &&
            IsOnlyEmptyParagraph(cell.Content))
        {
            return height;
        }

        // Collect paragraphs (and content-control wrappers) so we know first/last for spacing collapse.
        // Non-paragraph content between two paragraphs SEPARATES them: w:contextualSpacing suppresses
        // spacing only against the immediately preceding/following PARAGRAPH, so a paragraph that
        // follows a drawing is not adjacent to the one before it however the two styles compare.
        // Collapsing across the gap sank wedding/08's "GROOM'S FULL NAME" — its cell is Title,
        // inline oval (a WordArtElement), Title, and the two contextual Titles are three list entries
        // apart in the document but were neighbours once the drawing was filtered out.
        //
        // What stands between the paragraphs (a nested table, WordArt, a floating table the text wraps
        // round) is charged where it stands, before the paragraph after it — blocks[i] before paragraph
        // i, the last entry after the last paragraph — so a floating table knows where it is anchored.
        var paragraphs = new List<ParagraphElement>();
        var separatedFromPrevious = new HashSet<int>();
        List<List<DocumentElement>> blocks = [[]];
        var sawNonParagraph = false;
        foreach (var element in cell.Content)
        {
            var cellParagraph = element as ParagraphElement ?? (element as ContentControlElement)?.CellParagraph;

            // The empty end-of-cell mark after a nested table takes no height and none of its spacing
            // (ParagraphElement.IsCollapsedCellMark carries the probe).
            if (cellParagraph is {IsCollapsedCellMark: true})
            {
                continue;
            }

            if (cellParagraph is not null)
            {
                // The shared ContentControlElement wrapper keeps the layout-cache key identical
                // across the measure/render pipeline stages.
                if (sawNonParagraph)
                {
                    separatedFromPrevious.Add(paragraphs.Count);
                    sawNonParagraph = false;
                }

                paragraphs.Add(cellParagraph);
                blocks.Add([]);
                continue;
            }

            if (element is TableElement {Properties.IsFloating: false} or WordArtElement or HorizontalRuleElement)
            {
                blocks[^1].Add(element);
                sawNonParagraph = true;
            }
            else if (element is TableElement floatingTable &&
                     CellFloatWrap.Wraps(floatingTable))
            {
                // A floating table takes no place in the flow, so the paragraphs either side of it stay
                // neighbours; it only moves the text that meets it.
                blocks[^1].Add(floatingTable);
            }
        }

        // The width the cell's text really has — a single-line cell's text is measured unbounded, but a
        // floating table in it still stands in the cell.
        var cellContentWidth = cellWidth - (float) (padding.Horizontal + margin.Horizontal);
        CellFloatWrap? floatWrap = null;

        // The after-spacing of what stands before a block (already in the height), and the after the
        // block leaves for the paragraph that follows it: a WordArt's own, nothing after a table.
        float carriedAfter;
        float blockAfter;

        void Charge(List<DocumentElement> standing)
        {
            foreach (var element in standing)
            {
                switch (element)
                {
                    case TableElement {Properties.IsFloating: true} floatingTable:
                    {
                        // Where the Fragmenter's cell arm stands it: at its offset under the previous
                        // paragraph's space-after, which the height already holds, at the width its
                        // columns take in the cell.
                        var floating = floatingTable.Properties;
                        var floatingWidth = TableLayout.CalculateColumnWidths(floatingTable, TableLayout.GetColumnCount(floatingTable), cellContentWidth, measurer).Sum();
                        var floatingHeight = NestedTableHeight(floatingTable, floatingWidth, measurer);
                        (floatWrap ??= new()).Add(floatingTable, (float) floating.FloatingXOffsetPoints, height + (float) floating.FloatingYOffsetPoints, floatingWidth, floatingHeight);
                        break;
                    }
                    case TableElement nestedTable:
                        // Measured as laid out: the same column widths and row heights the Fragmenter's
                        // LayoutNestedTable places it with, at the cell's content width. A flat 50pt stood in
                        // for every nested table, which ran resumes/06's one-line skill bars (13.8pt in Word)
                        // 36pt tall each and put its last skill row on a fourth page.
                        height += NestedTableHeight(nestedTable, contentWidth, measurer);
                        carriedAfter = 0;
                        blockAfter = 0;
                        break;
                    case WordArtElement wordArt:
                        // Inline WordArt occupies its own band in the cell exactly as it does in the body
                        // flow, where RenderWordArt advances CurrentY by the same height. Leaving it out
                        // sized the row without it while the render still consumed the space, so the cell
                        // overflowed and pushed content onto a further page (brochures/08 went 2 pages to
                        // 3). Measure and render have to agree. Its paragraph's spacing comes with it, as
                        // the Fragmenter's cell arm places it: what its before adds over the after already
                        // charged, then its own after (wedding/08's badge).
                        height += Math.Max(0f, (float) wordArt.SpacingBeforePoints - carriedAfter) + (float) wordArt.HeightPoints + (float) wordArt.SpacingAfterPoints;
                        carriedAfter = (float) wordArt.SpacingAfterPoints;
                        blockAfter = carriedAfter;
                        break;
                    case HorizontalRuleElement:
                        // An HTML <hr>: the 6pt slot the Fragmenter's cell arm stands it in, under the
                        // after already charged, leaving none.
                        height += 6;
                        carriedAfter = 0;
                        blockAfter = 0;
                        break;
                }
            }
        }

        float previousAfter = 0;
        var previousContextual = false;
        string? previousStyleId = null;
        for (var i = 0; i < paragraphs.Count; i++)
        {
            carriedAfter = previousAfter;
            blockAfter = 0;
            Charge(blocks[i]);

            // Measured at exactly the width the cell render lays out at — the render path
            // subtracts the paragraph's own indents internally and draws list markers into the
            // hanging area, so no extra marker inset belongs here.
            var para = paragraphs[i];
            var lines = measurer.LayoutParagraphForMeasurement(para, contentWidth);
            var props = para.Properties;

            // A nested table between two paragraphs takes the previous paragraph's after-spacing with
            // it — the placement charges that after BEFORE the table and then starts the next paragraph
            // from a zero after — so this paragraph's before is charged in full rather than collapsed
            // against an after that no longer borders it. A WordArt leaves its own after instead.
            if (separatedFromPrevious.Contains(i))
            {
                previousAfter = blockAfter;
            }

            // Cell padding sits between the border and the content area; paragraph
            // spacing-before/after lives inside that content area, so the two stack; Word does
            // not collapse them. Between consecutive paragraphs Word charges max(after, before), not the sum
            // (verified against Word XPS baselines), so only the excess of this paragraph's
            // before over the previous paragraph's after adds height. w:contextualSpacing
            // drops a paragraph's own half of that gap against a same-style neighbour, exactly
            // as the placement path does (ParagraphGap, Fragmenter's cell arm). Measuring
            // without the collapse sized the row as if every suppressed gap were paid while the
            // render drew the paragraphs tight, so the row carried the difference as dead space
            // below its content: letters/04's four 18pt-after RecipientAddress lines left 54pt
            // of it, and the salutation and everything under it — down to the footer contact
            // strip, which landed in the navy band — shifted down the page by that much.
            var previousIsParagraph = i > 0 &&
                                      !separatedFromPrevious.Contains(i);
            var (keptAfter, keptBefore) = ParagraphGap.Between(previousAfter, previousContextual, previousStyleId, previousIsParagraph, props);

            // Where the space in front of this paragraph begins: the previous paragraph's foot.
            var gapTop = height - previousAfter;

            // The previous paragraph's after is already in the height; what it does not keep
            // against this one comes back out.
            height += keptAfter - previousAfter + keptBefore;

            // Paragraph borders (w:pBdr) reserve their rules and w:space in the cell exactly as the
            // placement path draws them (Fragmenter's cell border run): the group's first member
            // charges the top edge, its last the bottom, mirroring SharesBorderGroupWith so a run of
            // same-bordered paragraphs pays each edge once. Measure and placement must agree or the
            // row under-sizes and the content overflows it. The top edge and a w:between rule are
            // charged above the first line, where the placement puts them.
            var paragraphBorders = props.Borders is {HasAnyBorder: true} borders ? borders : null;
            if (paragraphBorders != null)
            {
                var opensGroup = i == 0 ||
                                 separatedFromPrevious.Contains(i) ||
                                 !paragraphs[i - 1].Properties.SharesBorderGroupWith(props);
                if (opensGroup &&
                    BorderStroke.Draws(paragraphBorders.Top))
                {
                    height += (float) (BorderStroke.ParagraphEdgeReserve(paragraphBorders.Top) + props.BorderTopSpacePoints);
                }

                // A member continuing the group under a w:between rule pays the rule and its space on
                // either side (ParagraphProperties.BorderBetweenReservePoints).
                if (!opensGroup)
                {
                    height += (float) props.BorderBetweenReservePoints;
                }
            }

            // A paragraph that meets a floating table sets beside it, at the strip's width, or goes
            // under it, as the Fragmenter's cell arm places it (CellFloatWrap).
            if (floatWrap != null &&
                lines.Count > 0)
            {
                var (lineTop, _, stripWidth, constrained) = floatWrap.Place(gapTop, height, lines[0], 0, cellContentWidth);
                height = lineTop;
                if (constrained)
                {
                    lines = measurer.LayoutParagraphForMeasurement(para, cell.Properties.SingleLine ? UnboundedWidth : stripWidth);
                }
            }

            foreach (var lineHeight in lines)
            {
                height += lineHeight;
            }

            if (paragraphBorders != null)
            {
                var closesGroup = i == paragraphs.Count - 1 ||
                                  separatedFromPrevious.Contains(i + 1) ||
                                  !props.SharesBorderGroupWith(paragraphs[i + 1].Properties);
                if (closesGroup &&
                    BorderStroke.Draws(paragraphBorders.Bottom))
                {
                    height += (float) (BorderStroke.ParagraphEdgeReserve(paragraphBorders.Bottom) + props.BorderBottomSpacePoints);
                }
            }

            // The LAST paragraph's after-spacing stacks on the cell's bottom margin, same as
            // inter-paragraph spacing: Word sizes the row as margins + lines + full after
            // (measured on table_default_style: tblCellMar 3pt/3pt, Normal 8pt-after, one
            // 12pt line -> Word row 31pt = 3 + 16.97 + 8 + 3, where overlapping the two
            // predicts 28pt).
            height += (float) props.SpacingAfterPoints;
            previousAfter = (float) props.SpacingAfterPoints;
            previousContextual = props.ContextualSpacing;
            previousStyleId = ParagraphGap.StyleKey(props);
        }

        // A slide's row ends at the descent of its text's last line (IParagraphMeasurer.BodyEndTrim).
        if (paragraphs.Count > 0 &&
            blocks[^1].Count == 0)
        {
            height -= measurer.BodyEndTrim(paragraphs[^1], contentWidth);
        }

        carriedAfter = previousAfter;
        Charge(blocks[^1]);

        // The paragraph that ends the cell gives its after up to contextual spacing like any other:
        // against the next cell's first paragraph, or the row's own end mark
        // (ParagraphGap.DropsCellEndAfter).
        if (paragraphs.Count > 0 &&
            ParagraphGap.DropsCellEndAfter(row, cell))
        {
            height -= previousAfter;
        }

        // The cell reaches the foot of every floating table its text wraps round, whatever stands beside
        // it (CellFloatWrap). The height already holds the bottom padding, so the foot is the height.
        if (floatWrap != null)
        {
            height = Math.Max(height, floatWrap.Extent);
        }

        return height;
    }

    // A nested table's height at the given content width: its rows as CalculateRowHeights sizes them,
    // interior edges included, exactly as the Fragmenter's TableGeometry does for its placement.
    static float NestedTableHeight(TableElement table, float width, IParagraphMeasurer measurer)
    {
        var colCount = TableLayout.GetColumnCount(table);
        if (colCount == 0 || table.Rows.Count == 0)
        {
            return 0;
        }

        var colWidths = TableLayout.CalculateColumnWidths(table, colCount, width, measurer);
        var total = 0f;
        foreach (var rowHeight in CalculateRowHeights(table, colWidths, measurer, addInteriorBorders: true))
        {
            total += rowHeight;
        }

        return total;
    }

    static bool IsOnlyEmptyParagraph(IReadOnlyList<DocumentElement> content)
    {
        if (content.Count != 1)
        {
            return false;
        }

        return content[0] is ParagraphElement {Runs.Count: 0};
    }

    /// <summary>
    /// Height contribution of a btLr / tbRl cell: what its paragraphs would ask with their text taken
    /// out, a line at each mark's pitch. The text itself asks nothing of the row; it wraps against the
    /// height the row takes from its other cells, breaking mid-word where a word is longer than that.
    /// Word-probed (_probe_rotated, a 20pt rotated "Header" in rows of their own): beside one 20pt
    /// line the row is that line's height and the word sets as "He / ad / er"; beside four lines the
    /// row is four lines tall and the word stands whole; alone, or beside an empty cell, the row is one
    /// line of the default 11pt mark, and the word breaks a letter a column. A 36pt mark grows that
    /// row to a 36pt line, while 8pt or 72pt text leaves it where it was. feature_capture/01's
    /// rotated "Header" is the corpus case, set "Hea / der" in its 24pt row.
    /// </summary>
    public static float MeasureVerticalCellHeight(
        TableCell cell,
        CellSpacing padding,
        CellSpacing margin,
        IParagraphMeasurer measurer)
    {
        var height = (float) (padding.Vertical + margin.Vertical);
        foreach (var element in cell.Content)
        {
            var properties = element switch
            {
                ParagraphElement paragraph => paragraph.Properties,
                ContentControlElement {Runs.Count: > 0} => new(),
                _ => null
            };

            if (properties != null)
            {
                height += measurer.MeasureParagraphHeightWithWidth(new()
                {
                    Runs = [],
                    Properties = properties
                }, UnboundedWidth);
            }
        }

        return height;
    }
}
