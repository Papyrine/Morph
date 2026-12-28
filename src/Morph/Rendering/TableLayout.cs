/// <summary>
/// Shared table layout calculations used by both rendering backends.
/// </summary>
static class TableLayout
{
    // The content Word gives an empty cell when it fits columns to their content
    // (ColumnContentWidthSteps).
    const float emptyCellContentWidth = 0.3f;

    internal static int GetColumnCount(TableElement table)
    {
        if (table.Properties.GridColumnWidths?.Count > 0)
        {
            return table.Properties.GridColumnWidths.Count;
        }

        var maxSpan = 0;
        foreach (var row in table.Rows)
        {
            var rowSpan = row.GridBefore + row.GridAfter;
            foreach (var cell in row.Cells)
            {
                rowSpan += cell.Properties.GridSpan;
            }

            if (rowSpan > maxSpan)
            {
                maxSpan = rowSpan;
            }
        }

        return maxSpan;
    }

    /// <summary>
    /// Resolves the effective cell padding ("cell margin" in Word's UI). OOXML's
    /// <c>w:tblCellMar</c> appears at three scopes: table-level default
    /// (<see cref="TableProperties.DefaultCellPadding"/>), row-level override via
    /// <c>w:tblPrEx</c> (<see cref="TableRow.OverrideCellPadding"/>), and per-cell
    /// <c>w:tcMar</c> (<see cref="TableCellProperties.Padding"/>). Cell wins, then row, then table.
    /// </summary>
    ///
    /// Given the <paramref name="row"/>, the TOP and BOTTOM sides are the row's, not the cell's: every
    /// cell takes the largest top and the largest bottom any cell in its row declares. XPS-read on
    /// <c>_probe_cellheights</c>: a four-cell row with a 40pt top on one cell and a 30pt bottom on
    /// another is 40 + 13.8 + 30pt tall, and the text of all four — the margin-less top- and
    /// bottom-aligned cells included — sits on one baseline 40pt down; 20 and 50pt read the same way.
    /// Read per cell, the row came out as the taller of the two cells alone.
    internal static CellSpacing GetEffectivePadding(TableCellProperties cellProps, TableProperties tableProps, TableRow? row = null)
    {
        var own = OwnPadding(cellProps, tableProps, row);
        if (row is null ||
            tableProps.IsSlideTable)
        {
            return own;
        }

        var (rowTop, rowBottom) = RowVerticalPadding(row, tableProps);
        var top = Math.Max(own.Top, rowTop);
        var bottom = Math.Max(own.Bottom, rowBottom);
        if (top == own.Top &&
            bottom == own.Bottom)
        {
            return own;
        }

        return own with
        {
            Top = top,
            Bottom = bottom
        };
    }

    /// <summary>
    /// A vertical merge's margins: its top as its head row shares it, and its BOTTOM as its LAST row
    /// shares it, the row the merged box ends in. XPS-read on <c>_probe_vmergemar</c> (eight lines
    /// merged down two one-line rows, a 40pt bottom margin on the plain cell of one row): on the last
    /// row the table ran 39.7pt past the merged content, on the head row the head row grew to 54.1pt
    /// and the table ended at the content. newsletters/04's sidebar ends 14.4pt below its caption, the
    /// bottom margin of the two text cells beside the merge's last row.
    /// </summary>
    internal static CellSpacing MergePadding(TableCellProperties cellProps, TableProperties tableProps, TableRow head, TableRow last)
    {
        var padding = GetEffectivePadding(cellProps, tableProps, head);
        if (ReferenceEquals(head, last))
        {
            return padding;
        }

        var own = OwnPadding(cellProps, tableProps, head);
        return padding with
        {
            Bottom = Math.Max(own.Bottom, RowVerticalPadding(last, tableProps).Bottom)
        };
    }

    /// <summary>
    /// The margins of the part of a merge one page holds, the rows <paramref name="first"/> to
    /// <paramref name="last"/>: a part carried on from the page before takes its top margin from the row it
    /// opens in, as one that a page break cuts takes its bottom margin from the row it is cut under.
    /// </summary>
    internal static CellSpacing MergePadding(TableCellProperties cellProps, TableProperties tableProps, TableRow head, TableRow first, TableRow last)
    {
        var padding = MergePadding(cellProps, tableProps, head, last);
        if (ReferenceEquals(head, first))
        {
            return padding;
        }

        return padding with
        {
            Top = Math.Max(OwnPadding(cellProps, tableProps, head).Top, RowVerticalPadding(first, tableProps).Top)
        };
    }

    internal static CellSpacing OwnPadding(TableCellProperties cellProps, TableProperties tableProps, TableRow? row) =>
        cellProps.Padding ?? row?.OverrideCellPadding ?? tableProps.DefaultCellPadding;

    /// <summary>
    /// The top and bottom cell margins a row applies to every one of its cells: the largest each
    /// side declares across the row (see <see cref="GetEffectivePadding"/>).
    /// </summary>
    internal static (double Top, double Bottom) RowVerticalPadding(TableRow row, TableProperties tableProps)
    {
        if (row.Cells.Count == 0)
        {
            var fallback = OwnPadding(new(), tableProps, row);
            return (fallback.Top, fallback.Bottom);
        }

        double top = 0;
        double bottom = 0;
        foreach (var cell in row.Cells)
        {
            var padding = OwnPadding(cell.Properties, tableProps, row);
            top = Math.Max(top, padding.Top);
            bottom = Math.Max(bottom, padding.Bottom);
        }

        return (top, bottom);
    }

    /// <summary>
    /// The height a row's declared <c>w:trHeight</c> commits it to, margins included, or null when it
    /// declares none. XPS-read on <c>_probe_cellheights</c> / <c>_probe_exact12</c> /
    /// <c>_probe_exact15</c> (identical in compatibility modes 12 and 15): an atLeast floor is the
    /// CONTENT box and both of the row's margins stack outside it — 60pt under 40/20pt margins draws
    /// 120.7pt, under 20/10pt 90.1pt (resumes/06's 158.4pt summary row under an 18pt top margin draws
    /// 176.5pt) — while an exact height already holds the TOP margin and only the bottom one is added:
    /// 60pt draws 79.9 / 70.3 / 99.7 / 60.0 / 99.7 / 60.1pt under top/bottom margins of
    /// 40/20, 20/10, 10/40, 40/0, 0/40 and 0/0.
    /// </summary>
    internal static float? DeclaredRowHeight(TableRow row, TableProperties tableProps)
    {
        if (row.HeightPoints is not { } declared)
        {
            return null;
        }

        var (top, bottom) = RowVerticalPadding(row, tableProps);
        return (float) (row.IsExactHeight ? declared + bottom : declared + top + bottom);
    }

    /// <summary>
    /// Cell margin (the gap *outside* the border). OOXML doesn't expose a row-level override
    /// for this — <c>w:tblPrEx</c> only carries <c>w:tblCellMar</c>, which Morph maps to
    /// padding. The <see cref="TableCellProperties.Margin"/> field is reserved for HTML
    /// inputs; DOCX inputs always leave it null.
    /// </summary>
    internal static CellSpacing GetEffectiveMargin(TableCellProperties cellProps, TableProperties tableProps) =>
        cellProps.Margin ?? tableProps.DefaultCellMargin;

    /// <summary>
    /// How far a cell's drawn box sits inside its layout slot under the detached-border model
    /// (<c>w:tblCellSpacing</c> &gt; 0), per edge. Word-probed at 2/6/12pt
    /// (<c>_probe_cellspacing</c>): every gap in the drawn result is 2 × spacing between the
    /// FACING rules plus one rule width — cell-to-cell from the two neighbours' single insets
    /// meeting, frame-to-cell from the outer cell taking a DOUBLE inset on its table-edge sides
    /// (measured 11/27/52px at 150 DPI, 2 × spacing plus the rules' half-widths on either side
    /// of the gap). So each inset is the spacing PLUS the edge's declared width
    /// (<see cref="SpacingInset"/>): a rule's centre sits one width further from the slot edge
    /// than the spacing alone. Read as 2 × spacing centre to centre, <c>table_cell_spacing/01</c>
    /// drew its 1pt rules with 8px facing gaps against Word's 10 and its table 7px short of
    /// Word's 188 (four inner gaps of one width each). Row extras ride on the slot heights
    /// (<see cref="TableHeightCalculator"/> widens the first and last slots), so the vertical
    /// insets here stay uniform; pass row context only for the box maths, not the measure.
    /// </summary>
    internal static CellSpacing CellSpacingInsets(TableProperties tableProps, int gridCol, int span, int totalCols, int rowIndex = -1, int totalRows = -1)
    {
        var spacing = tableProps.CellSpacingPoints;
        if (spacing <= 0)
        {
            return new(0);
        }

        var frame = Frame(tableProps);
        var (atLeft, atRight) = (gridCol == 0, gridCol + span >= totalCols);
        if (tableProps.IsRightToLeft)
        {
            (atLeft, atRight) = (atRight, atLeft);
        }

        var left = CellInset(tableProps, frame?.Left) + (atLeft ? SpacingInset(tableProps, frame?.Left) : 0);
        var right = CellInset(tableProps, frame?.Right) + (atRight ? SpacingInset(tableProps, frame?.Right) : 0);
        var top = CellInset(tableProps, frame?.Top) + (rowIndex == 0 ? SpacingInset(tableProps, frame?.Top) : 0);
        var bottom = CellInset(tableProps, frame?.Bottom) + (rowIndex >= 0 &&
                                                             rowIndex == totalRows - 1
            ? SpacingInset(tableProps, frame?.Bottom)
            : 0);
        return new(top, right, bottom, left);
    }

    /// <summary>
    /// One detached-model inset: the cell spacing plus the declared width of the rule on that edge
    /// (every cell draws the table's outer border under the model), zero width for an edge that
    /// draws nothing. See <see cref="CellSpacingInsets"/>.
    /// </summary>
    internal static double SpacingInset(TableProperties tableProps, BorderEdge? edge) =>
        tableProps.CellSpacingPoints + (edge != null &&
                                        BorderStroke.Draws(edge)
            ? edge.WidthPoints
            : 0);

    /// <summary>
    /// The inset every cell takes on an edge, where it meets its neighbour: <see cref="SpacingInset"/>
    /// with the cell's own rule (<see cref="TableProperties.DetachedCellRule"/>) in place of the
    /// frame's. The extra inset an outer cell takes on the table's edge keeps the frame's width.
    /// XPS-read on <c>_probe_htmlrows2</c> (HTML tables at `border` 8 and 1, 2026-10-31): the rows
    /// stand the 1 CSS px cell rules apart whatever the frame, and the first row's text drops by
    /// the frame's width once below the table's top.
    /// </summary>
    internal static double CellInset(TableProperties tableProps, BorderEdge? frameEdge) =>
        SpacingInset(tableProps, tableProps.DetachedCellRule ?? frameEdge);

    /// <summary>
    /// Half a cell edge's declared stack, which is how far it reaches into the cell — a vertical cell
    /// border is centred on the grid line it shares with its neighbour (see
    /// <c>BorderStroke.CellEdgeLines</c>), and the content sits at the LARGER of this and the cell
    /// margin. XPS-read on <c>_probe_cellmix</c> against Word's 5.4pt default margin: a 6pt single
    /// (half 3) leaves the text at 5.4, a 12pt (half 6) moves it to 6 and a 24pt (half 12) to 12 —
    /// the max, never the sum. A stacked family counts its whole stack: <c>_probe_cellfam</c>'s 3pt
    /// `double` insets by 4.8 for a 9pt stack. Zero for an edge that draws nothing.
    /// </summary>
    internal static double HalfBorder(BorderEdge? edge)
    {
        if (edge != null &&
            BorderStroke.Draws(edge))
        {
            return BorderStroke.Extent(edge.Style, edge.WidthPoints, BorderStroke.Scope.Cell) / 2;
        }

        return 0;
    }

    /// <summary>
    /// <see cref="HalfBorder"/> of the rules at the two ends of the table's FIRST row, which are what Word
    /// places a table by (<c>TableStyleParser.ResolveTableShifts</c>): zero at an end that draws none. Left
    /// is the end a right-to-left table starts at, which is its right one.
    /// </summary>
    internal static (double Left, double Right) OuterHalfBorders(TableElement table)
    {
        var row = table.Rows[0];
        if (row.Cells.Count == 0)
        {
            return (0, 0);
        }

        var totalColumns = GetColumnCount(table);
        var column = row.GridBefore;
        for (var index = 0; index < row.Cells.Count - 1; index++)
        {
            column += row.Cells[index].Properties.GridSpan;
        }

        var first = StatedCellBorders(row.Cells[0].Properties, table.Properties, 0, row.GridBefore, table.Rows.Count, totalColumns, row, table.Rows);
        var last = StatedCellBorders(row.Cells[^1].Properties, table.Properties, 0, column, table.Rows.Count, totalColumns, row, table.Rows);
        return (HalfBorder(first?.Left), HalfBorder(last?.Right));
    }

    /// <summary>
    /// The edges a cell DRAWS: its own (<see cref="ResolveCellBorders"/>), with every interior edge
    /// that its neighbour also draws, in a different border, settled to the one Word draws there
    /// (<see cref="BorderStroke.Winner"/>). Word draws ONE border on a line two cells share. An edge
    /// drawn on one side only is left as it is. Only the drawing changes: the rows keep the room
    /// the loser reserved and the text keeps its inset — border_style_variants' wave row, under a
    /// 2.25pt `triple` that loses to its `wave`, stands as tall in Word as the triple's stack makes
    /// it, where the wave's own band would have taken it up by a third.
    /// </summary>
    internal static CellBorders? DrawnCellBorders(TableCellProperties cellProps, TableProperties tableProps, int rowIndex, int colIndex, int totalRows, int totalCols, TableRow? row, IReadOnlyList<TableRow>? rows)
    {
        var own = StatedCellBorders(cellProps, tableProps, rowIndex, colIndex, totalRows, totalCols, row, rows);
        if (own == null ||
            row == null ||
            rows == null ||
            tableProps.CellSpacingPoints > 0)
        {
            return AsPlaced(own, tableProps);
        }

        var span = Math.Max(1, cellProps.GridSpan);
        var merged = cellProps.VerticalMerge != VerticalMergeType.None;
        var left = colIndex > 0 ? Facing(row, rowIndex, colIndex - 1, BorderSides.Right) : null;
        var right = colIndex + span < totalCols ? Facing(row, rowIndex, colIndex + span, BorderSides.Left) : null;
        var top = rowIndex > 0 && !merged ? Facing(RowAt(rows, rowIndex - 1), rowIndex - 1, colIndex, BorderSides.Bottom) : null;
        var bottom = rowIndex < totalRows - 1 && !merged ? Facing(RowAt(rows, rowIndex + 1), rowIndex + 1, colIndex, BorderSides.Top) : null;

        var settled = own with
        {
            Left = Settle(left, own.Left, theirsFirst: true),
            Right = Settle(right, own.Right, theirsFirst: false),
            Top = Settle(top, own.Top, theirsFirst: true),
            Bottom = Settle(bottom, own.Bottom, theirsFirst: false)
        };
        if (settled == own)
        {
            return AsPlaced(own, tableProps);
        }

        return AsPlaced(settled, tableProps);

        BorderEdge? Facing(TableRow? facingRow, int facingRowIndex, int gridColumn, BorderSides side)
        {
            if (Covering(facingRow, gridColumn) is not (var properties, var start))
            {
                return null;
            }

            if (side is BorderSides.Top or BorderSides.Bottom &&
                properties.VerticalMerge != VerticalMergeType.None)
            {
                return null;
            }

            return StatedCellBorders(properties, tableProps, facingRowIndex, start, totalRows, totalCols, facingRow, rows)?.Edge(side);
        }

        static BorderEdge Settle(BorderEdge? theirs, BorderEdge mine, bool theirsFirst)
        {
            if (theirs is not {IsVisible: true} ||
                !mine.IsVisible ||
                theirs == mine)
            {
                return mine;
            }

            if (theirsFirst)
            {
                return BorderStroke.Winner(theirs, mine);
            }

            return BorderStroke.Winner(mine, theirs);
        }
    }

    /// <summary>The border round a table, each side where it is drawn (<see cref="AsPlaced"/>).</summary>
    internal static CellBorders? Frame(TableProperties tableProps) =>
        AsPlaced(tableProps.DefaultBorders, tableProps);

    /// <summary>
    /// Borders as the file states them, each on the side it is drawn at: a right-to-left table's left one is
    /// drawn at the right, where its columns start, and its right one at the left (<see cref="TableProperties.IsRightToLeft"/>).
    /// </summary>
    static CellBorders? AsPlaced(CellBorders? stated, TableProperties tableProps)
    {
        if (stated == null ||
            !tableProps.IsRightToLeft ||
            stated.Left == stated.Right)
        {
            return stated;
        }

        return stated with
        {
            Left = stated.Right,
            Right = stated.Left
        };
    }

    /// <summary>The edges a cell has by its own borders and its table's, each on the side it is drawn at.</summary>
    internal static CellBorders? ResolveCellBorders(TableCellProperties cellProps, TableProperties tableProps, int rowIndex, int colIndex, int totalRows, int totalCols, TableRow? row = null, IReadOnlyList<TableRow>? rows = null) =>
        AsPlaced(StatedCellBorders(cellProps, tableProps, rowIndex, colIndex, totalRows, totalCols, row, rows), tableProps);

    static CellBorders? StatedCellBorders(TableCellProperties cellProps, TableProperties tableProps, int rowIndex, int colIndex, int totalRows, int totalCols, TableRow? row = null, IReadOnlyList<TableRow>? rows = null)
    {
        // A cell's own w:tcBorders wins for every side it DECLARES; the sides it leaves out keep the
        // table-level cascade below (CellBorders.Declared). A record that states all four sides is
        // the whole answer.
        if (cellProps.Borders is {Declared: BorderSides.All} declared)
        {
            return declared;
        }

        var cascade = CascadeCellBorders(cellProps, tableProps, rowIndex, colIndex, totalRows, totalCols, row, rows);
        return cellProps.Borders?.Over(cascade) ?? cascade;
    }

    static CellBorders? CascadeCellBorders(TableCellProperties cellProps, TableProperties tableProps, int rowIndex, int colIndex, int totalRows, int totalCols, TableRow? row, IReadOnlyList<TableRow>? rows)
    {
        // w:tblPrEx row-level overrides take precedence over the table's defaults.
        var outer = row?.OverrideBorders ?? tableProps.DefaultBorders;
        var insideH = row?.OverrideInsideHBorder ?? tableProps.InsideHorizontalBorder;
        var insideV = row?.OverrideInsideVBorder ?? tableProps.InsideVerticalBorder;

        if (outer == null &&
            insideH == null &&
            insideV == null)
        {
            return null;
        }

        // Detached-border model (w:tblCellSpacing > 0): every cell renders as an isolated
        // box with the table's *outer* border applied to all four edges. The inside
        // borders never appear because adjacent cells don't share an edge — there's a gap.
        if (tableProps.CellSpacingPoints > 0 &&
            outer != null)
        {
            return new()
            {
                Top = outer.Top,
                Bottom = outer.Bottom,
                Left = outer.Left,
                Right = outer.Right
            };
        }

        var isFirstRow = rowIndex == 0;
        var isLastRow = rowIndex == totalRows - 1;
        var isFirstCol = colIndex == 0;
        var isLastCol = colIndex == totalCols - 1;

        // A neighbouring cell's EXPLICIT w:tcBorders suppresses the style-inherited inside border
        // on the shared edge: Word's conflict rule lets a direct `nil` beat a table-style border
        // from either side of the edge. Without this, a layout table whose cells nil their own
        // borders still grew rules wherever a nilled cell abutted one with no w:tcBorders at all —
        // the neighbour inherited the style's insideH/insideV for the same edge and drew it
        // (newsletters/04's column dividers and byline rules, which Word renders borderless).
        // A neighbour whose explicit facing edge is VISIBLE changes nothing here: both cells then
        // draw the same edge, which overdraws harmlessly.
        var span = Math.Max(1, cellProps.GridSpan);
        var suppressLeft = FacingEdgeExplicitlyInvisible(FacingCell(rows, row, rowIndex, colIndex - 1)?.Borders, BorderSides.Right);
        var suppressRight = FacingEdgeExplicitlyInvisible(FacingCell(rows, row, rowIndex, colIndex + span)?.Borders, BorderSides.Left);
        var suppressTop = FacingEdgeExplicitlyInvisible(FacingCell(rows, RowAt(rows, rowIndex - 1), rowIndex - 1, colIndex)?.Borders, BorderSides.Bottom);
        var suppressBottom = FacingEdgeExplicitlyInvisible(FacingCell(rows, RowAt(rows, rowIndex + 1), rowIndex + 1, colIndex)?.Borders, BorderSides.Top);

        return new()
        {
            Top = isFirstRow ? outer?.Top ?? BorderEdge.None : suppressTop ? BorderEdge.None : insideH ?? BorderEdge.None,
            Bottom = isLastRow ? outer?.Bottom ?? BorderEdge.None : suppressBottom ? BorderEdge.None : insideH ?? BorderEdge.None,
            Left = isFirstCol ? outer?.Left ?? BorderEdge.None : suppressLeft ? BorderEdge.None : insideV ?? BorderEdge.None,
            Right = isLastCol ? outer?.Right ?? BorderEdge.None : suppressRight ? BorderEdge.None : insideV ?? BorderEdge.None
        };
    }

    // Only a side the neighbour actually DECLARES invisible suppresses the shared rule; a side it
    // simply does not mention inherits the same cascade this cell does and changes nothing.
    static bool FacingEdgeExplicitlyInvisible(CellBorders? facing, BorderSides side) =>
        facing?.DeclaresInvisible(side) == true;

    /// <summary>
    /// The cell whose declaration governs the given grid position, following a vertical-merge
    /// continuation up to its span head — the merged region is ONE cell, so its head's explicit
    /// borders speak for every row it covers.
    /// </summary>
    static TableCellProperties? FacingCell(IReadOnlyList<TableRow>? rows, TableRow? cellsRow, int rowIndex, int gridColumn)
    {
        var facing = CellCovering(cellsRow, gridColumn);
        if (facing is not {VerticalMerge: VerticalMergeType.Continue, Borders: null} || rows == null)
        {
            return facing;
        }

        return mergeHeads.GetValue(rows, MergeHeads).GetValueOrDefault((rowIndex, gridColumn), facing);
    }

    // The cell a vertical merge starts from, by the row and grid column of each cell that continues it. One
    // pass down the table: FacingCell is asked for every edge of every row, and walking up to the head each
    // time took a merge of 4,000 rows 2.7 GB. Weakly keyed, as verticalMergeContinueStarts is.
    static readonly ConditionalWeakTable<IReadOnlyList<TableRow>, Dictionary<(int Row, int Column), TableCellProperties>> mergeHeads = [];

    static Dictionary<(int Row, int Column), TableCellProperties> MergeHeads(IReadOnlyList<TableRow> rows)
    {
        var heads = new Dictionary<(int Row, int Column), TableCellProperties>();

        // The head of each grid column in the row before, null where no cell stands: a continuation under
        // such a gap has no head.
        var above = new List<TableCellProperties?>();
        for (var rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            var row = rows[rowIndex];
            var column = 0;
            for (; column < row.GridBefore; column++)
            {
                Set(column, null);
            }

            foreach (var cell in row.Cells)
            {
                var properties = cell.Properties;
                var end = column + Math.Max(1, properties.GridSpan);
                for (; column < end; column++)
                {
                    if (properties.VerticalMerge != VerticalMergeType.Continue)
                    {
                        Set(column, properties);
                    }
                    else if (column < above.Count &&
                             above[column] is { } head)
                    {
                        heads[(rowIndex, column)] = head;
                    }
                }
            }

            if (column < above.Count)
            {
                above.RemoveRange(column, above.Count - column);
            }
        }

        return heads;

        void Set(int column, TableCellProperties? properties)
        {
            while (above.Count <= column)
            {
                above.Add(null);
            }

            above[column] = properties;
        }
    }

    static TableRow? RowAt(IReadOnlyList<TableRow>? rows, int rowIndex)
    {
        if (rows != null &&
            rowIndex >= 0 &&
            rowIndex < rows.Count)
        {
            return rows[rowIndex];
        }

        return null;
    }

    /// <summary>The cell whose grid span covers <paramref name="gridColumn"/>, or null.</summary>
    static TableCellProperties? CellCovering(TableRow? row, int gridColumn) =>
        Covering(row, gridColumn)?.Properties;

    /// <summary>The cell whose grid span covers <paramref name="gridColumn"/> and the grid column it starts at, or null.</summary>
    static (TableCellProperties Properties, int Start)? Covering(TableRow? row, int gridColumn)
    {
        if (row == null || gridColumn < row.GridBefore)
        {
            return null;
        }

        var start = row.GridBefore;
        foreach (var cell in row.Cells)
        {
            var width = Math.Max(1, cell.Properties.GridSpan);
            if (gridColumn < start + width)
            {
                return (cell.Properties, start);
            }

            start += width;
        }

        return null;
    }

    /// <summary>
    /// Resolves the table's column widths against the width available to it.
    ///
    /// <para><b>OverflowsTextColumn.</b> An AUTOFIT table is squeezed to fit
    /// <paramref name="availableWidth"/>; a FIXED-layout one (<c>w:tblLayout w:type="fixed"</c>)
    /// keeps its declared grid verbatim even when that is wider, because Word lets it bleed past
    /// the margins. That is how a template's banner table spans the full page:
    /// <c>nonstandard_main_part_name</c>'s header declares a 625.4pt grid at a -79.65pt indent
    /// inside a 487.35pt column, and Word draws it edge to edge — squeezing it to the column left
    /// the bar stopping 78% across the page. It matches the contract
    /// <see cref="TableProperties.IsAutoFit"/> already documented.</para>
    /// </summary>
    internal static float[] CalculateColumnWidths(TableElement table, int colCount, float availableWidth, IParagraphMeasurer? measurer = null)
    {
        var widths = new float[colCount];
        foreach (var _ in ColumnWidthSteps(table, colCount, availableWidth, measurer, widths))
        {
        }

        return widths;
    }

    /// <summary>
    /// <see cref="CalculateColumnWidths"/> as steps, for a caller that can leave the work between them:
    /// one after each row whose cells' content is measured, which an autofit table's is and a long
    /// one's takes a while. <paramref name="widths"/>, an element to a column and all zero, holds the
    /// answer once the last has been taken, and nothing of use before.
    /// </summary>
    internal static IEnumerable<int> ColumnWidthSteps(TableElement table, int colCount, float availableWidth, IParagraphMeasurer? measurer, float[] widths)
    {
        // Under compatibility modes 12 and 14 the text column bounds the TEXT extent, and the border
        // box may run the cell margins wider (TableProperties.WidthOverhangPoints, Word-probed): a
        // percentage is taken of that outdented box and an over-wide autofit table squeezes to it,
        // while a grid that fits the column keeps it — compatibility_mode_14's 539.5pt grid on a
        // 540pt column stays put, so the plain autofit grow below still targets the column.
        var outdented = availableWidth + (float) table.Properties.WidthOverhangPoints;

        var gridWidths = table.Properties.GridColumnWidths;
        var isAutoFit = table.Properties.IsAutoFit;

        // An over-wide table squeezes to the column only when it declares no width of its own. XPS-read
        // on _probe_wide12 / _probe_wide15 (2026-09-05): a 630pt dxa table on a 468pt column keeps its
        // 630pt whether autofit or fixed, left-aligned (running off the page), centred on the column's
        // centre (−9 to 621) or right-aligned to the column's right edge; a 120% pct table is 561.6
        // (mode 15) and 575.4 (mode 12, the outdented box). business-plans/15's cover is such a table —
        // 630pt centred, its title set in two lines — and squeezing it to the column wrapped the title
        // to three. A table with no w:tblW (or w:tblW auto) still squeezes, as before.
        var squeezes = isAutoFit &&
                       table.Properties.PreferredWidthPoints == null &&
                       !table.Properties.FillContainer;

        // w:tblGrid defines the columns and the per-cell w:tcW is advisory, so the grid wins when they
        // disagree. labels/13 is the proof: its grid is 11376 twips, exactly the text column, while its
        // cells declare 11724 (+17.4pt). Word lays the sheet out at the grid; read from the tcW sum
        // the label columns run off the page.
        //
        // An authored grid is Word's starting point under autofit too: autofit adjusts columns to
        // their content, it does not discard the grid. The loop below takes a width only from a
        // single-span cell carrying an explicit w:tcW, so without the grid a column covered only by
        // spanned cells stays at zero and splits the leftover evenly with its neighbours.
        // newsletters/06's newspaper tables declare [42.4, 141.6, 14.0, 9.0, 157.5, 13.5, 4.5, 7.3,
        // 150.2]pt; ignoring the grid flattens five columns to their 176.4pt total divided five ways,
        // the middle column draws 114pt against Word's 156, and the document runs to 6 pages against
        // Word's 4.
        var gridIsAuthoritative = gridWidths is {Count: > 0};

        var hasExplicitWidths = false;
        var columnHasExplicitWidth = new bool[colCount];

        foreach (var row in table.Rows)
        {
            var gridColIndex = row.GridBefore;
            for (var cellIndex = 0; cellIndex < row.Cells.Count && gridColIndex < colCount; cellIndex++)
            {
                var cell = row.Cells[cellIndex];
                var props = cell.Properties;
                var span = props.GridSpan;

                if (span == 1 &&
                    props.WidthPoints.HasValue)
                {
                    widths[gridColIndex] = Math.Max(widths[gridColIndex], (float) props.WidthPoints.Value);
                    columnHasExplicitWidth[gridColIndex] = true;
                    hasExplicitWidths = true;
                }
                else if (span == 1 &&
                         props.WidthFraction.HasValue)
                {
                    // Percent-preferred cell (w:tcW type="pct"): resolve against the table's
                    // available width so a 45% layout cell gets 45%, not an equal share.
                    widths[gridColIndex] = Math.Max(widths[gridColIndex], (float) (props.WidthFraction.Value * availableWidth));
                    columnHasExplicitWidth[gridColIndex] = true;
                    hasExplicitWidths = true;
                }

                gridColIndex += span;
            }
        }

        // A column whose cells give it no width, alone or in a span, is sized to its text whatever the
        // grid says of it: FitColumns has the rule and its evidence. The rest of this method is for a
        // table whose cells speak for every column.
        if (isAutoFit &&
            measurer != null &&
            StatedColumns(table, colCount, out var stated))
        {
            foreach (var row in ContentBasedColumnWidthSteps(table, colCount, outdented, measurer, widths, stated))
            {
                yield return row;
            }

            yield break;
        }

        // w:tblGrid is a CACHE of the layout Word last performed, not an input: the authoritative
        // preferred widths are w:tblW and the per-cell w:tcW. Because Word writes the grid out of
        // its own fitted layout, the grid is normally the BETTER number of the two — it already has
        // Word's content fitting baked in, and re-deriving it here can only drift. Measured over
        // the 285 corpus tables that carry a full single-span dxa w:tcW cover, the two never
        // disagree in SHAPE: normalise each to fractions of its own total and the largest
        // per-column difference anywhere is 0.10pp (agendas-minutes/13), median 0.00pp. labels/13's
        // 348-twip gap is 0.01pp of shape — a pure uniform scale, not a different layout.
        //
        // A grid that disagrees in shape is therefore not a variant reading, it is STALE: a
        // generator wrote w:tcW without asking Word to re-lay the table out. "Stocktake export
        // template v2.docx" declares a Name column of 6374tw against the grid's 1849tw — 32.7pp of
        // shape, two orders of magnitude past anything authored — and Word lays it out at the
        // w:tcW. Rendering the grid gave that column 88.6pt against Word's 258 and wrapped its
        // heading to five lines instead of two.
        //
        // So only a provably stale grid hands over to the seeded autofit below; a grid that agrees
        // with the cells keeps its long-standing verbatim treatment, which is what newsletters/05
        // needs (grid and w:tcW identical at [131.5, 52.8, 367.8]pt — re-fitting it moved the body
        // column 8pt off Word). Tables with no grid at all are left alone too: the explicit-widths
        // branch below already handles them and nothing shows it is wrong. Fixed-layout tables keep
        // the grid because they are sized verbatim rather than fitted, and
        // header_full_bleed_banner's 625.4pt banner grid depends on it.
        var explicitWidthsCoverAllColumns = hasExplicitWidths &&
                                            Array.TrueForAll(columnHasExplicitWidth, _ => _);

        if (explicitWidthsCoverAllColumns &&
            isAutoFit &&
            measurer != null &&
            GridShapeIsStale(gridWidths, widths))
        {
            // The declared widths seed the fit, which writes the fitted ones over them.
            var declared = Array.ConvertAll(widths, _ => (StatedWidth?) new StatedWidth(_, null));
            foreach (var row in ContentBasedColumnWidthSteps(table, colCount, outdented, measurer, widths, declared))
            {
                yield return row;
            }

            yield break;
        }

        if (table.Properties is {FillContainer: true, PreferredWidthPoints: null} &&
            gridIsAuthoritative &&
            Total(gridWidths!) is var gridTotal &&
            gridTotal > outdented * (table.Properties.PreferredWidthFraction ?? 1.0) + 0.5)
        {
            var target = (float) (outdented * (table.Properties.PreferredWidthFraction ?? 1.0));
            if (!explicitWidthsCoverAllColumns)
            {
                Array.Clear(widths);
                for (var i = 0; i < Math.Min(colCount, gridWidths!.Count); i++)
                {
                    widths[i] = (float) gridWidths[i];
                }
            }
            else if (isAutoFit &&
                     measurer != null)
            {
                var declared = Array.ConvertAll(widths, _ => (StatedWidth?) new StatedWidth(_, null));
                foreach (var row in ContentBasedColumnWidthSteps(table, colCount, outdented, measurer, widths, declared))
                {
                    yield return row;
                }

                yield break;
            }

            NarrowColumns(table, widths, target);
        }
        else if (hasExplicitWidths &&
            !gridIsAuthoritative)
        {
            var totalExplicitWidth = 0f;
            var columnsWithoutWidth = 0;
            foreach (var width in widths)
            {
                totalExplicitWidth += width;
                if (width == 0)
                {
                    columnsWithoutWidth++;
                }
            }

            // Zero-width (flexible) columns share the space the table has left over. When the table
            // declares its own width (w:tblW dxa / CSS px width → PreferredWidthPoints) that leftover
            // is measured against the DECLARED width, not the whole text column: Word sizes
            // html_table_styled's `width:400px` table's Flexible column to 400px − 100px − 200px, not
            // to the page. Only when the table has no declared width does the flexible column fill
            // the available column, and then only in a fixed layout or under a spanned cell that states
            // a width: any other of an automatic table was sized to its text above.
            var fillTarget = table.Properties.PreferredWidthPoints is { } declaredWidth
                ? Math.Min((float) declaredWidth, availableWidth)
                : availableWidth;
            if (columnsWithoutWidth > 0 &&
                totalExplicitWidth < fillTarget)
            {
                var remainingWidth = fillTarget - totalExplicitWidth;
                var perColumnWidth = remainingWidth / columnsWithoutWidth;
                for (var i = 0; i < colCount; i++)
                {
                    if (widths[i] == 0)
                    {
                        widths[i] = perColumnWidth;
                    }
                }

                // Recompute after filling in zero-width columns
                totalExplicitWidth = fillTarget;
            }

            if (totalExplicitWidth > outdented &&
                squeezes)
            {
                // Autofit with no declared width only: a FIXED-layout table, or one with a w:tblW of
                // its own, keeps its widths even when they overflow the text column — see
                // OverflowsTextColumn below and the probe note above.
                var scale = outdented / totalExplicitWidth;
                for (var i = 0; i < colCount; i++)
                {
                    widths[i] *= scale;
                }
            }
            else if (totalExplicitWidth > 0 &&
                     table.Properties.FillContainer)
            {
                // Only grow columns when the table explicitly asked to (w:tblW w:type="pct"),
                // to the PCT TARGET — fraction × container — and then regardless of
                // tblLayout: Word scales a FIXED-layout pct table's columns to the target too
                // (cards/01's card table declares tcW 10800 under tblW 5000pct on an 11520
                // grid — Word lays the column out at 11520, and the 36pt shortfall squeezed
                // the card-back placeholder into 6 lines vs Word's 5). The fraction matters:
                // labels/15 is 4880 pct (97.6%) and its widths already sum to exactly that —
                // scaling it to 100% shifted all eight label columns. When w:tblW is dxa, the
                // table is a fixed size; when it's missing or auto, Word fits to content and
                // leaves whitespace on the right.
                var target = (float) (outdented * (table.Properties.PreferredWidthFraction ?? 1.0));
                if (totalExplicitWidth < target)
                {
                    var scale = target / totalExplicitWidth;
                    for (var i = 0; i < colCount; i++)
                    {
                        widths[i] *= scale;
                    }
                }
            }
        }
        else if (gridWidths is {Count: > 0})
        {
            for (var i = 0; i < colCount && i < gridWidths.Count; i++)
            {
                widths[i] = (float) gridWidths[i];
            }

            if (gridWidths.Count < colCount)
            {
                var avgWidth = 0f;
                foreach (var gw in gridWidths)
                {
                    avgWidth += (float) gw;
                }

                avgWidth /= gridWidths.Count;
                for (var i = gridWidths.Count; i < colCount; i++)
                {
                    widths[i] = avgWidth;
                }
            }

            var totalWidth = 0f;
            foreach (var width in widths)
            {
                totalWidth += width;
            }

            if (totalWidth > outdented &&
                totalWidth > 0 && squeezes)
            {
                // Autofit with no declared width only, as in the explicit-widths branch above.
                var scale = outdented / totalWidth;
                for (var i = 0; i < colCount; i++)
                {
                    widths[i] *= scale;
                }
            }
            else if (table.Properties.FillContainer &&
                     totalWidth > 0 &&
                     table.Properties.PreferredWidthPoints == null)
            {
                // Same grow rule for grid-only widths: pct tables of ANY layout grow to their pct
                // target (see the explicit-widths branch), and no other. The cells here declare a
                // width for every column, and the declared widths are the table's size.
                // agendas-minutes/14's centred w:tblW="auto" table declares 461.8pt of w:tcW on a
                // 468pt column and Word draws it 461.8pt wide, centred, 3.1pt in from each margin;
                // table_text_direction's 300pt of cells on a 451pt column likewise stays 300pt.
                // Growing them moved every column edge and the wraps with it. A column that only a
                // spanned cell declares counts: two rows of 300 + 150pt and 150 + 300pt over three
                // columns stay 450pt on a 468pt one.
                // A grid up to half a point over comes here too: it is the percentage in whole twips.
                var target = (float) (outdented * (table.Properties.PreferredWidthFraction ?? 1.0));
                if (totalWidth < target + 0.5f)
                {
                    var scale = target / totalWidth;
                    for (var i = 0; i < colCount; i++)
                    {
                        widths[i] *= scale;
                    }
                }
            }
        }
        else
        {
            // No explicit widths anywhere, and a fixed layout or no measurer to fit the columns with.
            var cellWidth = availableWidth / colCount;
            for (var i = 0; i < colCount; i++)
            {
                widths[i] = cellWidth;
            }
        }

        if (isAutoFit &&
            measurer != null)
        {
            foreach (var row in WidenToMinimumSteps(table, widths, measurer))
            {
                yield return row;
            }
        }
    }

    /// <summary>
    /// An autofit column narrower than its longest unbreakable word is widened to hold it, and the
    /// difference is taken from the other columns in proportion to their slack over their own
    /// minimums, so the table keeps its width. header_full_bleed_banner's first column is 1125
    /// twips (56.25pt) of grid, and its "Available" heading needs 59.1pt with padding; Word lays the
    /// column out at about 59pt and narrows Bill, Minister and Comment by about 2, 0.2 and 0.25pt —
    /// mostly Bill, which has the most room to give. Without it, the word is broken mid-word to fit
    /// the column (CanonicalParagraphMeasurer.SplitOverlong), which Word does only where no
    /// width is left to give: a FIXED-layout table, or columns already at their minimums.
    /// </summary>
    static IEnumerable<int> WidenToMinimumSteps(TableElement table, float[] widths, IParagraphMeasurer measurer)
    {
        var mins = new float[widths.Length];
        foreach (var row in ColumnContentWidthSteps(table, widths.Length, measurer, preferred: false, new float[widths.Length], mins))
        {
            yield return row;
        }

        var deficit = 0f;
        var slack = 0f;
        for (var i = 0; i < widths.Length; i++)
        {
            var difference = mins[i] - widths[i];
            if (difference > 0)
            {
                deficit += difference;
            }
            else
            {
                slack -= difference;
            }
        }

        // Within the wrap's own tolerance a word already fits, and there is nothing to move.
        if (deficit <= 0.01f || slack < deficit)
        {
            yield break;
        }

        var share = deficit / slack;
        for (var i = 0; i < widths.Length; i++)
        {
            if (mins[i] > widths[i])
            {
                widths[i] = mins[i];
            }
            else
            {
                widths[i] -= (widths[i] - mins[i]) * share;
            }
        }
    }

    /// <summary>
    /// Whether <c>w:tblGrid</c> describes a different column SHAPE than the cells' own
    /// <c>w:tcW</c> — the signature of a grid left stale by a generator that wrote cell widths
    /// without re-laying the table out. Each side is normalised to fractions of its own total, so
    /// a table whose grid and cells differ only by a uniform scale (labels/13, cards/*, wedding/03
    /// — all a w:tblW pct or dxa target applied to one side) reads as agreeing, which it does.
    ///
    /// The 2pp threshold sits two orders of magnitude clear of both populations: no authored
    /// corpus table exceeds 0.10pp, and the stale case that motivated this is 32.7pp.
    /// </summary>
    static bool GridShapeIsStale(IReadOnlyList<double>? gridWidths, float[] declaredWidths)
    {
        if (gridWidths == null ||
            gridWidths.Count != declaredWidths.Length)
        {
            return false;
        }

        var gridTotal = 0d;
        foreach (var width in gridWidths)
        {
            gridTotal += width;
        }

        var declaredTotal = 0f;
        foreach (var width in declaredWidths)
        {
            declaredTotal += width;
        }

        if (gridTotal <= 0 ||
            declaredTotal <= 0)
        {
            return false;
        }

        for (var i = 0; i < declaredWidths.Length; i++)
        {
            if (Math.Abs(gridWidths[i] / gridTotal - declaredWidths[i] / declaredTotal) > 0.02)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// What a table's cells state of each column's width, null where they state nothing. Whether they leave
    /// a column unsaid altogether, by a cell of its own and by a spanned one, is the answer; a width of 0
    /// says nothing, and keeps a column to its longest word.
    /// </summary>
    static bool StatedColumns(TableElement table, int colCount, out StatedWidth?[] stated)
    {
        stated = new StatedWidth?[colCount];
        var stoodIn = new bool[colCount];
        var saidOf = new bool[colCount];
        foreach (var row in table.Rows)
        {
            var column = row.GridBefore;
            foreach (var cell in row.Cells)
            {
                var span = Math.Max(1, cell.Properties.GridSpan);
                var width = StatedWidth.Of(cell.Properties);
                for (var i = column; i < Math.Min(column + span, colCount); i++)
                {
                    stoodIn[i] = true;
                    saidOf[i] |= width is {Points: > 0} or {Fraction: not null};
                }

                if (span == 1 &&
                    column < colCount)
                {
                    stated[column] = StatedWidth.Larger(stated[column], width);
                }

                column += span;
            }
        }

        // A column no cell stands in (w:gridBefore, w:gridAfter) has nothing but the grid.
        var grid = table.Properties.GridColumnWidths;
        var unsaid = false;
        for (var i = 0; i < colCount; i++)
        {
            unsaid |= stoodIn[i] && !saidOf[i];
            if (!stoodIn[i] &&
                i < grid?.Count)
            {
                stated[i] = new((float) grid[i], null);
            }
        }

        return unsaid;
    }

    /// <summary>
    /// Content-based autofit: the columns' content is measured (<see cref="ColumnContentWidthSteps"/>)
    /// and the table's width shared out among them (<see cref="FitColumns"/>).
    /// </summary>
    static IEnumerable<int> ContentBasedColumnWidthSteps(TableElement table, int colCount, float availableWidth, IParagraphMeasurer measurer, float[] widths, StatedWidth?[] stated)
    {
        var prefs = new float[colCount];
        var mins = new float[colCount];
        foreach (var row in ColumnContentWidthSteps(table, colCount, measurer, preferred: true, prefs, mins, stated))
        {
            yield return row;
        }

        FitColumns(table.Properties, availableWidth, widths, prefs, mins, stated);
    }

    /// <summary>
    /// Shares a table's width out among its columns as Word does, from each column's preferred width
    /// (what its cells state, or its text on one line where they state none) and its minimum (its
    /// longest word).
    ///
    /// <para>Read over COM on 136 tables (2026-12-24, <c>_probe_tables1</c>, <c>_probe_tables2</c>;
    /// compatibility modes 15 and 12 alike, <c>w:tblGrid</c> of 200 + 200pt, or unlike, or none: it
    /// moved nothing in any of them). "Alpha" and "Bravo two", 36.55 and 56.5pt with their margins,
    /// make a table of 93.05pt under no <c>w:tblW</c>, one of <c>auto</c> and one of 0; of 183.85 +
    /// 284.15 at 100%, 91.9 + 142.1 at 50% and 117.85 + 182.15 at 300pt, each in proportion to the
    /// text. A column stated 150pt keeps it while the others grow or shrink around it: beside
    /// 56.5 and 36.75pt it leaves 151.45 + 98.55 of 400pt, and 47.25 + 36.75 of 234. Only when the
    /// others are down to their longest words does it give way itself (126.55 + 36.7 + 36.75 of
    /// 200pt), and a table is never narrower than all its longest words (110pt under a
    /// <c>w:tblW</c> of 50). A <c>w:tblW</c> past the text column is kept.</para>
    ///
    /// <para>The same holds with every column stated: in "Stocktake export template v2.docx" the
    /// Challenges column declares 60.5pt but holds the unbreakable
    /// <c>Legislative/regulatory/constitutional</c>, and Word lays the column out at 149.3pt — exactly
    /// that token plus padding — then takes the 88.8pt back from the other six in proportion to their
    /// slack above their own minimums. The table total stays pinned to <c>w:tblW</c> (701.45pt there).</para>
    /// </summary>
    static void FitColumns(TableProperties tableProps, float availableWidth, float[] widths, float[] prefs, float[] mins, StatedWidth?[] stated)
    {
        var sumMin = Total(mins);
        var target = tableProps.PreferredWidthPoints is { } declared
            ? (float) declared
            : tableProps.FillContainer
                ? (float) (availableWidth * (tableProps.PreferredWidthFraction ?? 1.0))
                : Math.Min(availableWidth, ContentWidth(prefs, stated));

        target = Math.Max(target, Math.Min(sumMin, availableWidth));

        for (var i = 0; i < prefs.Length; i++)
        {
            if (stated[i]?.Fraction is { } fraction)
            {
                prefs[i] = Math.Max((float) fraction * target, mins[i]);
            }
        }

        var sumPref = Total(prefs);
        if (sumPref <= 0)
        {
            Array.Fill(widths, target / widths.Length);
            return;
        }

        // Even the longest words are wider than the text column.
        if (sumPref > target &&
            sumMin >= target)
        {
            for (var i = 0; i < widths.Length; i++)
            {
                widths[i] = mins[i] * target / sumMin;
            }

            return;
        }

        var statedPref = 0f;
        var statedMin = 0f;
        for (var i = 0; i < prefs.Length; i++)
        {
            if (stated[i] != null)
            {
                statedPref += prefs[i];
                statedMin += mins[i];
            }
        }

        var unstatedPref = sumPref - statedPref;
        var unstatedMin = sumMin - statedMin;

        // Room to spare goes to the columns that state no width, or to all where all do. Room wanting
        // comes from them too, down to their longest words, and only then from the others.
        var grows = sumPref <= target;
        var statedGives = grows ? unstatedPref <= 0 : statedPref + unstatedMin > target;
        for (var i = 0; i < widths.Length; i++)
        {
            var isStated = stated[i] != null;
            if (grows)
            {
                widths[i] = isStated == statedGives
                    ? prefs[i] * ((target - (statedGives ? 0 : statedPref)) / (statedGives ? statedPref : unstatedPref))
                    : prefs[i];
            }
            else if (isStated == statedGives)
            {
                var (least, most, room) = statedGives
                    ? (statedMin, statedPref, target - unstatedMin)
                    : (unstatedMin, unstatedPref, target - statedPref);
                widths[i] = mins[i] + (prefs[i] - mins[i]) * ((room - least) / (most - least));
            }
            else
            {
                widths[i] = statedGives ? mins[i] : prefs[i];
            }
        }
    }

    /// <summary>
    /// Takes what the columns of a table of a percentage width have past it out of them, each giving in
    /// proportion to its room above its cells' margins and a point, whatever its text, and none of them more
    /// than that.
    ///
    /// <para>XPS-read on 60 fixed-layout tables (2026-12-24, <c>_probe_cells6</c>, <c>_probe_cells7</c>: columns
    /// of 1000 + 3000, 3000 + 9000 and 2000 + 10000 twips at 16% to 120%, margins of 0, 108, 500 and 400
    /// twips, borders of none, 3pt and 6pt): 100 + 500pt at 25% of 468 come to 26.1 + 90.9 under 5.4pt
    /// margins, where in proportion to their widths they would be 19.5 + 97.5. The cells' own widths are what
    /// shrinks, and the grid's only where they give none. An autofit table does the same down to its longest
    /// words (<see cref="FitColumns"/>). A table of a width in points is left at its columns' own.</para>
    /// </summary>
    static void NarrowColumns(TableElement table, float[] widths, float target)
    {
        var least = new float[widths.Length];
        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            var column = row.GridBefore;
            foreach (var cell in row.Cells)
            {
                var properties = cell.Properties;
                if (properties.GridSpan <= 1 &&
                    column < widths.Length)
                {
                    var padding = GetEffectivePadding(properties, table.Properties, row);
                    var borders = ResolveCellBorders(properties, table.Properties, rowIndex, column, table.Rows.Count, widths.Length, row, table.Rows);
                    var room = Math.Max(padding.Left, HalfBorder(borders?.Left)) + Math.Max(padding.Right, HalfBorder(borders?.Right)) + 1;
                    least[column] = Math.Max(least[column], (float) room);
                }

                column += Math.Max(1, properties.GridSpan);
            }
        }

        var over = Total(widths) - target;
        var give = 0f;
        for (var i = 0; i < widths.Length; i++)
        {
            give += Math.Max(0, widths[i] - least[i]);
        }

        if (over <= 0 || give <= 0)
        {
            return;
        }

        var share = Math.Min(1, over / give);
        for (var i = 0; i < widths.Length; i++)
        {
            widths[i] -= Math.Max(0, widths[i] - least[i]) * share;
        }
    }

    static double Total(IReadOnlyList<double> columns)
    {
        var total = 0d;
        foreach (var column in columns)
        {
            total += column;
        }

        return total;
    }

    static float Total(ReadOnlySpan<float> columns)
    {
        var total = 0f;
        foreach (var column in columns)
        {
            total += column;
        }

        return total;
    }

    /// <summary>
    /// How wide a table that states no width is: its columns' preferred widths together, but wide enough
    /// that a column stated as a share of the table holds its own text and the rest hold theirs in what
    /// it leaves. Read over COM (2026-12-24, <c>_probe_tables2</c>) beside 93.25pt of other text: a column
    /// of 50% makes a table of 186.5pt, and one of 10% a table of 365.5, ten times its own text.
    /// </summary>
    static float ContentWidth(float[] prefs, StatedWidth?[] stated)
    {
        var shares = 0d;
        var rest = 0d;
        var width = 0d;
        for (var i = 0; i < prefs.Length; i++)
        {
            if (stated[i]?.Fraction is > 0 and var fraction)
            {
                shares += fraction;
                width = Math.Max(width, prefs[i] / fraction);
            }
            else
            {
                rest += prefs[i];
            }
        }

        if (shares == 0)
        {
            return Total(prefs);
        }

        return rest <= 0
            ? (float) width
            : shares >= 1
                ? float.MaxValue
                : (float) Math.Max(width, rest / (1 - shares));
    }

    /// <summary>
    /// Per column, the widest preferred (single-line natural) and minimum (longest unbreakable token)
    /// width over its cells, each with the cell's chrome, written into <paramref name="prefs"/> and
    /// <paramref name="mins"/>, which come in all zero. A column <paramref name="stated"/> in points
    /// prefers that width to its text's, unless its longest word is wider.
    /// <paramref name="preferred"/> false measures the minimums alone, leaving every preferred width
    /// zero. As steps, one after each row: this is where a table's content is measured for its columns,
    /// which for a long table is long work.
    /// </summary>
    static IEnumerable<int> ColumnContentWidthSteps(TableElement table, int colCount, IParagraphMeasurer measurer, bool preferred, float[] prefs, float[] mins, StatedWidth?[]? stated = null)
    {
        var tableProps = table.Properties;
        var spanned = new List<(int Start, int Span, float Preferred, float Minimum)>();

        for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            var gridColIndex = row.GridBefore;
            foreach (var cell in row.Cells)
            {
                if (gridColIndex >= colCount)
                {
                    break;
                }

                var props = cell.Properties;
                var span = Math.Max(1, props.GridSpan);

                if (props.VerticalMerge == VerticalMergeType.Continue)
                {
                    gridColIndex += span;
                    continue;
                }

                var padding = GetEffectivePadding(props, tableProps, row);
                var margin = GetEffectiveMargin(props, tableProps);

                // Word insets a cell's content by the LARGER of its margin and half its border, not
                // by their sum. Word-probed two ways at 150 DPI: sweeping the border 1/3/6pt against
                // a ZERO w:tblCellMar (_probe_autofitborder) the column grows by exactly one border
                // width — 2/6/12px over the content advance — while the same sweep against a 10pt
                // margin grows by nothing, which is what rules out the additive reading. The margin
                // sweep itself (_probe_autofit, 4/8/16/32 Courier New chars against 0/10/20pt) fits
                // width = advance + 2 × margin with no residual slack at all, so this half-border
                // term is the whole of what the engine was missing.
                //
                // It bites where the margin is small: 72 corpus scenarios declare a left/right
                // w:tblCellMar of 2pt or less, most of them exactly zero, and there any declared
                // border wins.
                var borders = ResolveCellBorders(props, tableProps, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows);
                var horizontalChrome = (float) (
                    Math.Max(padding.Left, HalfBorder(borders?.Left)) +
                    Math.Max(padding.Right, HalfBorder(borders?.Right)) +
                    margin.Horizontal);

                // Detached spacing (w:tblCellSpacing / HTML cellspacing) insets each cell's box
                // inside its slot, so the slot must carry the content width PLUS those insets —
                // without this term the spacing is paid out of the text measure and the columns
                // re-wrap.
                horizontalChrome += (float) CellSpacingInsets(tableProps, gridColIndex, span, colCount).Horizontal;

                var (cellPref, cellMin) = MeasureCellContentWidth(cell, measurer, preferred, tableProps.GridColumnWidths is not {Count: > 0});

                // w:noWrap keeps a cell's text on one line in a column that states no width. One that does
                // keeps it: 100pt held 170pt of text in two lines (read over COM, 2026-12-24).
                if (preferred &&
                    props is {NoWrap: true, WidthPoints: null, WidthFraction: null})
                {
                    cellMin = Math.Max(cellMin, cellPref);
                }

                // The minimums alone are asked for a word that would otherwise break: a cell with no
                // text needs no width for its padding's sake, a spanned cell's word is held by its
                // columns together, which an even share of it does not describe, and a rotated
                // cell's words run down the column rather than across it.
                if (!preferred &&
                    (cellMin <= 0 || span > 1 || props.TextDirection != CellTextDirection.LeftToRight))
                {
                    gridColIndex += span;
                    continue;
                }

                // An empty cell still holds 0.3pt of content. Read over COM (2026-12-16,
                // _probe_emptycell, _probe_pad12, _probe_padnormal): an empty cell between Word's bare
                // 0.5pt paddings is 1.3pt wide whether its mark is 4, 12 or 48pt and whether or not it
                // holds an empty run, and 0.3 past its paddings under 0, 5.4 and 10.8pt ones too.
                cellPref = Math.Max(cellPref, emptyCellContentWidth);
                cellMin = Math.Max(cellMin, emptyCellContentWidth);

                cellPref += horizontalChrome;
                cellMin += horizontalChrome;

                if (span > 1)
                {
                    // A spanned cell's own w:tcW is what its columns prefer together.
                    spanned.Add((gridColIndex, Math.Min(span, colCount - gridColIndex), Math.Max((float) (props.WidthPoints ?? cellPref), cellMin), cellMin));
                }
                else
                {
                    prefs[gridColIndex] = Math.Max(prefs[gridColIndex], cellPref);
                    mins[gridColIndex] = Math.Max(mins[gridColIndex], cellMin);
                }

                gridColIndex += span;
            }

            yield return rowIndex;
        }

        for (var i = 0; stated != null && i < colCount; i++)
        {
            if (stated[i] is {Points: { } points})
            {
                prefs[i] = Math.Max(points, mins[i]);
            }
        }

        // The narrower spans first, as a wider one may lie over them.
        foreach (var (start, span, spanPreferred, spanMinimum) in spanned.OrderBy(_ => _.Span))
        {
            Widen(prefs.AsSpan(start, span), spanPreferred);
            Widen(mins.AsSpan(start, span), spanMinimum);
        }
    }

    /// <summary>
    /// Widens the columns under a spanned cell until they hold it together, each in proportion to what
    /// it already is, so that a column no cell stands in alone gets nothing beside one that has some.
    /// Read over COM (2026-12-24, <c>_probe_tables2</c>): 140.75pt over "Alpha" and "Bravo two" is
    /// 55.3 + 85.45, over "Alpha" and an empty cell 107.9 + 32.85, and over "Alpha" stated 60pt and
    /// "Bravo two" 72.5 + 68.25.
    /// </summary>
    static void Widen(Span<float> columns, float needed)
    {
        var total = Total(columns);
        if (total >= needed)
        {
            return;
        }

        foreach (ref var column in columns)
        {
            column = total > 0 ? column * needed / total : needed / columns.Length;
        }
    }

    /// <summary>
    /// The width a nested table wants of its cell, and the least it can do with. Read over COM
    /// (2026-12-24, <c>_probe_tables3</c>, <c>_probe_tables4</c>): a <c>w:tblW</c> in points is both. Any
    /// other table wants what its cells state or their text takes, and can do with its longest words,
    /// whatever its grid, a percentage or a fixed layout says: "Inner" and "One two" want 83.65pt of a
    /// 200pt grid, fixed or not, and 200pt only where both cells state 100. Its indent is added.
    /// </summary>
    static (float Preferred, float Minimum) MeasureNestedTableWidth(TableElement table, IParagraphMeasurer measurer)
    {
        var indent = Math.Max(0, (float) table.Properties.IndentPoints);
        if (table.Properties.PreferredWidthPoints is { } declared)
        {
            return ((float) declared + indent, (float) declared + indent);
        }

        var colCount = GetColumnCount(table);
        var prefs = new float[colCount];
        var mins = new float[colCount];
        StatedColumns(table, colCount, out var stated);
        foreach (var _ in ColumnContentWidthSteps(table, colCount, measurer, preferred: true, prefs, mins, stated))
        {
        }

        return (ContentWidth(prefs, stated) + indent, Total(mins) + indent);
    }

    // gridless: whether the table has no grid of its own, as no HTML table has. Word's fit of one of those
    // (2026-12-24, the grids it wrote for chunks of 16pt Calibri) holds each paragraph's side indents with its
    // text, as a document's table does: a <p> with a 45pt margin each side makes a 105.9pt column of 11.3pt of
    // text. But a list item it holds with its marker's room once more than its indent has: 67.7pt for the 7.7pt
    // of an item 36pt in whose marker hangs 18pt. And a first line's indent it leaves out.
    static (float Preferred, float Minimum) MeasureCellContentWidth(TableCell cell, IParagraphMeasurer measurer, bool preferred, bool gridless)
    {
        var pref = 0f;
        var min = 0f;

        // Lines that run down the column take their height of its width, spacing included and whatever the
        // row's height: "Alpha two" at 11pt makes a column of 24.9pt, 34.9 with 10pt after it, and at 20pt
        // one of 36.15 (read over COM, 2026-12-24, _probe_tables4, _probe_tables6).
        if (cell.Properties.TextDirection != CellTextDirection.LeftToRight)
        {
            foreach (var paragraph in cell.Content.OfType<ParagraphElement>())
            {
                pref += measurer.MeasureParagraphHeightWithWidth(paragraph, float.MaxValue / 4);
            }

            return (pref, pref);
        }

        foreach (var element in cell.Content)
        {
            if (element is TableElement {Properties.IsFloating: false} nested)
            {
                var (nestedPreferred, nestedMinimum) = MeasureNestedTableWidth(nested, measurer);
                pref = Math.Max(pref, nestedPreferred);
                min = Math.Max(min, nestedMinimum);
                continue;
            }

            // WordArt in the line, which is no more broken than a picture is.
            if (element is WordArtElement wordArt)
            {
                pref = Math.Max(pref, (float) wordArt.WidthPoints);
                min = Math.Max(min, (float) wordArt.WidthPoints);
                continue;
            }

            // A content control is measured as the paragraph the cell draws it as (LayoutCellFragment), the
            // one instance, which keeps the layout caches' key the same throughout.
            var para = element as ParagraphElement ?? (element as ContentControlElement)?.CellParagraph;
            if (para == null)
            {
                continue;
            }

            if (gridless &&
                para.Properties is {Numbering: null} indented &&
                (indented.FirstLineIndentPoints != 0 || indented.HangingIndentPoints != 0))
            {
                para = new()
                {
                    Runs = para.Runs,
                    Properties = indented with
                    {
                        FirstLineIndentPoints = 0,
                        HangingIndentPoints = 0
                    }
                };
            }

            var natural = 0f;
            if (preferred)
            {
                natural = measurer.MeasureUnwrappedWidth(para);
            }

            // Minimum width: the longest unbreakable token (e.g. "john@company.com"), which is the
            // paragraph laid out at a 1pt measure — every word on its own line, widest one wins.
            var minimum = measurer.MeasureLongestTokenWidth(para);

            if (gridless &&
                para.Properties is {Numbering: not null, HangingIndentPoints: var marker})
            {
                natural += (float) marker;
                minimum += (float) marker;
            }

            pref = Math.Max(pref, WholeTwips(natural));
            min = Math.Max(min, WholeTwips(minimum));
        }

        return (pref, min);
    }

    // Word holds a column's text in whole twips, the width of the text rounded up. Read off the grids it saves
    // (Word 16, 2026-12-28): 1,008 tables in modes 12 and 15, Arial, Calibri and Times New Roman, with and
    // without margins and with borders of 0, 0.5, 3 and 6pt, every one the linear width rounded up and its
    // chrome. The hundredth of a twip is what single precision may put on a width that is whole.
    static float WholeTwips(float points) =>
        MathF.Ceiling(points * 20 - 0.01f) / 20;

    // Vertical-merge occupancy, one pass per table: row index → the starting grid columns of
    // that row's vMerge-Continue cells. The span/height lookups walk rows through this map
    // instead of rescanning each row's cells from column zero for every Restart cell, which
    // is O(rows² × cells) on merge-heavy tables. A row accumulates into a merge run exactly
    // when a cell STARTS at the merge's grid column and is a Continue — a row whose cells jump
    // past the column ends the run. Weakly keyed per parsed table, so
    // concurrent conversions and repeated measure/render passes share one map.
    static readonly ConditionalWeakTable<TableElement, HashSet<int>[]> verticalMergeContinueStarts = [];

    static HashSet<int>[] GetVerticalMergeContinueStarts(TableElement table) =>
        verticalMergeContinueStarts.GetValue(table, static keyTable =>
        {
            var map = new HashSet<int>[keyTable.Rows.Count];
            for (var r = 0; r < keyTable.Rows.Count; r++)
            {
                var starts = new HashSet<int>();
                var col = keyTable.Rows[r].GridBefore;
                foreach (var cell in keyTable.Rows[r].Cells)
                {
                    if (cell.Properties.VerticalMerge == VerticalMergeType.Continue)
                    {
                        starts.Add(col);
                    }

                    col += cell.Properties.GridSpan;
                }

                map[r] = starts;
            }

            return map;
        });

    internal static float CalculateVerticalMergeHeight(TableElement table, int startRowIndex, int gridColIndex, float[] rowHeights)
    {
        var height = rowHeights[startRowIndex];
        var endRow = VerticalMergeEndRow(table, startRowIndex, gridColIndex);
        for (var r = startRowIndex + 1; r <= endRow; r++)
        {
            height += rowHeights[r];
        }

        return height;
    }

    /// <summary>The last row a vertical merge starting at <paramref name="startRowIndex"/> in <paramref name="gridColIndex"/> spans; the start row itself when nothing continues it.</summary>
    internal static int VerticalMergeEndRow(TableElement table, int startRowIndex, int gridColIndex)
    {
        var continueStarts = GetVerticalMergeContinueStarts(table);
        var endRow = startRowIndex;
        for (var r = startRowIndex + 1; r < table.Rows.Count; r++)
        {
            if (!continueStarts[r].Contains(gridColIndex))
            {
                break;
            }

            endRow = r;
        }

        return endRow;
    }

    /// <summary>The row a vertical merge covering <paramref name="rowIndex"/> in <paramref name="gridColIndex"/> starts at; the row itself when no merge continues there.</summary>
    internal static int VerticalMergeStartRow(TableElement table, int rowIndex, int gridColIndex)
    {
        var continueStarts = GetVerticalMergeContinueStarts(table);
        var startRow = rowIndex;
        while (startRow > 0 &&
               continueStarts[startRow].Contains(gridColIndex))
        {
            startRow--;
        }

        return startRow;
    }

    /// <summary>
    /// The edges a vertical merge draws, one record per row it spans. Word-read with 6pt edges on a
    /// three-row merge (<c>_probe_vborders</c> / <c>_probe_vborders2</c>): the TOP is the head's and
    /// the BOTTOM is the LAST cell's — the head's own bottom is never drawn, nor a continuation's own
    /// top or bottom mid-span — while each row's stretch of the left and right edges is that row's
    /// own cell's (a head declaring a left edge draws it beside its first row only). resumes/06's
    /// rule under "Bachelor of Arts" is a last continuation's <c>w:bottom</c> the head does not repeat.
    /// </summary>
    internal static CellBorders[] MergeSegmentBorders(TableElement table, int startRowIndex, int endRowIndex, int gridColIndex, int colCount)
    {
        var segments = new CellBorders[endRowIndex - startRowIndex + 1];
        for (var rowIndex = startRowIndex; rowIndex <= endRowIndex; rowIndex++)
        {
            var row = table.Rows[rowIndex];
            var properties = CellCovering(row, gridColIndex) ?? new TableCellProperties();
            var resolved = ResolveCellBorders(properties, table.Properties, rowIndex, gridColIndex, table.Rows.Count, colCount, row, table.Rows) ?? new CellBorders();
            segments[rowIndex - startRowIndex] = resolved with
            {
                Top = rowIndex == startRowIndex ? resolved.Top : BorderEdge.None,
                Bottom = rowIndex == endRowIndex ? resolved.Bottom : BorderEdge.None
            };
        }

        return segments;
    }

    internal static int CalculateVerticalMergeRowSpan(TableElement table, int startRowIndex, int gridColIndex)
    {
        var continueStarts = GetVerticalMergeContinueStarts(table);
        var rowSpan = 1;
        for (var r = startRowIndex + 1; r < table.Rows.Count; r++)
        {
            if (!continueStarts[r].Contains(gridColIndex))
            {
                break;
            }

            rowSpan++;
        }

        return rowSpan;
    }

    /// <summary>
    /// Calculates the effective line height for table cell measurement (compact, no boost).
    /// </summary>
    // autoHeight is the Auto-rule height for this line, supplied by the caller because it depends
    // on the line's fragments: an inline image contributes its height unscaled while only the text
    // line box is multiplied (see each backend's AutoLineHeight). Passing it in keeps this
    // measurement path identical to the render path — they diverged before, so a table row holding
    // an image grew with the line multiplier here even though the rendered line did not.
    internal static float CalculateCompactLineHeight(float naturalHeight, float autoHeight, ParagraphProperties properties) =>
        properties.LineSpacingRule switch
        {
            LineSpacingRule.Exactly => (float) properties.LineSpacingPoints,
            LineSpacingRule.AtLeast => Math.Max(naturalHeight, (float) properties.LineSpacingPoints),
            _ => autoHeight
        };
}
