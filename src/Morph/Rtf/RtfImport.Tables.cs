namespace Morph;

partial class RtfImport
{
    // The most tables that stand in one another. Each is three elements deeper in the markup.
    const int maxTables = 24;

    // What the last \trowd and the words after it say, which hold for every row until the next. A table in a table
    // has its own (\nesttableprops), and leaves that of the table round it alone.
    RtfRow outerRow = new();
    RtfRow nestedRow = new();

    RtfRow Row
    {
        get => state.InNestedRow ? nestedRow : outerRow;
        set
        {
            if (state.InNestedRow)
            {
                nestedRow = value;
            }
            else
            {
                outerRow = value;
            }
        }
    }

    bool FormatRow()
    {
        var row = Row;
        var cell = row.Next;
        switch (reader.Word)
        {
            case "trowd":
                Row = new();
                return true;
            case "cellx":
                if (row.Cells.Count < RtfRow.MaxCells)
                {
                    row = row with {Cells = [.. row.Cells, cell with {End = Length}]};
                }

                Row = row with {Next = new()};
                return true;
            case "ts":
                row = row with {Style = Number};
                break;
            case "trleft":
                row = row with {Left = Length};
                break;
            case "tblind":
                row = row with {Indent = Length};
                break;
            case "trgaph":
                // Nothing to a table in a table, whose margins are zero but for those of \trpaddl and \trpaddr
                // (Word 16, 2026-12-24)
                row = row with {Gap = state.InNestedRow ? 0 : Math.Max(Length, 0)};
                break;
            case "trpaddl":
                row = row with {LeftMargin = Math.Max(Length, 0)};
                break;
            case "trpaddr":
                row = row with {RightMargin = Math.Max(Length, 0)};
                break;
            case "trpaddt":
                row = row with {TopMargin = Math.Max(Length, 0)};
                break;
            case "trpaddb":
                row = row with {BottomMargin = Math.Max(Length, 0)};
                break;
            case "trql":
                row = row with {Alignment = "left"};
                break;
            case "trqc":
                row = row with {Alignment = "center"};
                break;
            case "trqr":
                row = row with {Alignment = "right"};
                break;
            case "trrh":
                row = row with {Height = Length};
                break;
            case "trhdr":
                row = row with {Header = IsOn};
                break;
            case "trkeep":
                row = row with {KeepsWhole = IsOn};
                break;
            case "rtlrow":
                row = row with {RightToLeft = true};
                break;
            case "ltrrow":
                row = row with {RightToLeft = false};
                break;
            case "trautofit":
                row = row with {AutoFits = IsOn};
                break;
            case "trftsWidth":
                row = row with {WidthKind = Number};
                break;
            case "trwWidth":
                row = row with {Width = Math.Max(Length, 0)};
                break;
            case "trspdl":
                // Half of it on each side of a cell
                row = row with {Spacing = Math.Max(Length, 0)};
                break;
            case "tbllkhdrrows":
                row = row with {Look = row.Look | RtfTableParts.FirstRow};
                break;
            case "tbllklastrow":
                row = row with {Look = row.Look | RtfTableParts.LastRow};
                break;
            case "tbllkhdrcols":
                row = row with {Look = row.Look | RtfTableParts.FirstCol};
                break;
            case "tbllklastcol":
                row = row with {Look = row.Look | RtfTableParts.LastCol};
                break;
            case "tbllknorowband":
                row = row with {Look = row.Look & ~RtfTableParts.Band1Horz};
                break;
            case "tbllknocolband":
                row = row with {Look = row.Look & ~RtfTableParts.Band1Vert};
                break;
            case "clmgf":
                cell = cell with {MergesAcross = true};
                break;
            case "clmrg":
                cell = cell with {MergedAcross = true};
                break;
            case "clvmgf":
                cell = cell with {MergesDown = true};
                break;
            case "clvmrg":
                cell = cell with {MergedDown = true};
                break;
            case "clvertalt":
                cell = cell with {Alignment = null};
                break;
            case "clvertalc":
                cell = cell with {Alignment = "center"};
                break;
            case "clvertalb":
                cell = cell with {Alignment = "bottom"};
                break;
            case "cltxlrtb":
                cell = cell with {Direction = null};
                break;
            case "cltxtbrl":
                cell = cell with {Direction = "tbRl"};
                break;
            case "cltxbtlr":
                cell = cell with {Direction = "btLr"};
                break;
            case "cltxlrtbv":
                cell = cell with {Direction = "lrTbV"};
                break;
            case "cltxtbrlv":
                cell = cell with {Direction = "tbRlV"};
                break;
            case "clpadt":
                // Word has the top and the left the wrong way round, in what it writes as in what it reads
                cell = cell with {LeftMargin = Math.Max(Length, 0)};
                break;
            case "clpadl":
                cell = cell with {TopMargin = Math.Max(Length, 0)};
                break;
            case "clpadb":
                cell = cell with {BottomMargin = Math.Max(Length, 0)};
                break;
            case "clpadr":
                cell = cell with {RightMargin = Math.Max(Length, 0)};
                break;
            case "clNoWrap":
                cell = cell with {NoWrap = IsOn};
                break;
            case "clftsWidth":
                cell = cell with {WidthKind = Number};
                break;
            case "clwWidth":
                cell = cell with {Width = Math.Max(Length, 0)};
                break;
            case "clcbpat":
                cell = cell with {Shading = cell.Shading with {Fill = Number}};
                break;
            case "clcfpat":
                cell = cell with {Shading = cell.Shading with {Pattern = Number}};
                break;
            case "clshdng":
                cell = cell with {Shading = cell.Shading with {Percent = Number}};
                break;
            default:
                if (!reader.Word.StartsWith("cl", StringComparison.Ordinal) ||
                    RtfShading.HatchOf(reader.Word[2..]) is not { } hatch)
                {
                    return false;
                }

                cell = cell with {Shading = cell.Shading with {Hatch = hatch}};
                break;
        }

        Row = row with {Next = cell};
        return true;
    }

    void EndCell(int nesting)
    {
        EndParagraph(nesting);
        if (story.Tables is not [.., var table])
        {
            return;
        }

        table.Cells.Add(table.Cell.ToString());
        Count(table.Cell.Length);
        table.Cell.Clear();
    }

    void EndRow(int nesting)
    {
        // Text after the last cell's end is a cell of its own
        if (story.Runs.Count > 0 &&
            IsInTable)
        {
            EndCell(nesting);
        }

        while (story.Tables.Count > nesting)
        {
            EndTable();
        }

        if (story.Tables.Count < nesting)
        {
            return;
        }

        var table = story.Tables[^1];
        if (table.Cells.Count == 0)
        {
            return;
        }

        table.Rows.Add((nesting > 1 ? nestedRow : outerRow, table.Cells));
        table.Cells = [];
    }

    // Puts the innermost table where it stands: in the cell round it, or in the story.
    void EndTable()
    {
        var table = story.Tables[^1];
        if (table.Cells.Count > 0)
        {
            EndRow(story.Tables.Count);
        }

        story.Tables.RemoveAt(story.Tables.Count - 1);
        var markup = story.Blocks;
        var start = markup.Length;
        if (table.Rows.Count > 0)
        {
            AppendTable(markup, table);
        }

        // Paragraphs said to be in a table that has no cell for them
        markup.Append(table.Cell);
        Count(markup.Length - start);
    }

    void AppendTable(StringBuilder markup, RtfTable table)
    {
        var rows = table.Rows.ConvertAll(_ => (_.Row, Cells: Laid(_.Row, _.Cells)));
        var edges = EdgesOf(rows.SelectMany(_ => _.Cells.Select(cell => cell.End).Prepend(_.Cells[0].Start)));
        var first = rows[0].Row;
        markup.Append("<w:tbl><w:tblPr>");
        if (tableStyles.TryGetValue(first.Style, out var style) &&
            !style.IsPlainTable)
        {
            markup.Append($"""<w:tblStyle w:val="T{first.Style}"/>""");
        }

        if (first.RightToLeft)
        {
            markup.Append("<w:bidiVisual/>");
        }

        markup.Append(
            first switch
            {
                {WidthKind: 2, Width: > 0} => $"""<w:tblW w:w="{first.Width}" w:type="pct"/>""",
                {WidthKind: 3, Width: > 0} => $"""<w:tblW w:w="{first.Width}" w:type="dxa"/>""",
                _ => """<w:tblW w:w="0" w:type="auto"/>"""
            });
        if (first.Alignment != "left")
        {
            markup.Append($"""<w:jc w:val="{first.Alignment}"/>""");
        }

        if (first.Spacing > 0)
        {
            markup.Append($"""<w:tblCellSpacing w:w="{first.Spacing}" w:type="dxa"/>""");
        }

        // \trleft is where the row's first grid line is, whatever its rule and the document's mode, and \tblind is
        // w:tblInd (XPS-read, 2026-12-25, modes 12, 14 and 15): under a rule of 6pt text a \trgaph of 5.4pt in
        // starts at 77.5 for \trleft0, and with a \tblind0 as well at 80.5 in mode 15 and at 72.1 before.
        markup.Append($"""<w:tblInd w:w="{first.Indent ?? edges[0]}" w:type="dxa"{(first.Indent == null ? WordDraft.AtGridLine : "")}/>""");
        if (!first.AutoFits)
        {
            markup.Append("""<w:tblLayout w:type="fixed"/>""");
        }

        AppendMargins(markup, "tblCellMar", MarginsOf(first));
        markup.Append(
            $"""<w:tblLook w:firstRow="{Uses(RtfTableParts.FirstRow)}" w:lastRow="{Uses(RtfTableParts.LastRow)}" w:firstColumn="{Uses(RtfTableParts.FirstCol)}" w:lastColumn="{Uses(RtfTableParts.LastCol)}" w:noHBand="{1 - Uses(RtfTableParts.Band1Horz)}" w:noVBand="{1 - Uses(RtfTableParts.Band1Vert)}"/></w:tblPr><w:tblGrid>""");
        foreach (var width in ColumnsOf(rows.SelectMany(_ => _.Cells), edges, first.AutoFits))
        {
            markup.Append($"""<w:gridCol w:w="{width}"/>""");
        }

        markup.Append("</w:tblGrid>");
        foreach (var (row, cells) in rows)
        {
            AppendRow(markup, row, cells, edges, first);
        }

        markup.Append("</w:tbl>");

        int Uses(RtfTableParts part) =>
            (first.Look & part) == 0 ? 0 : 1;
    }

    void AppendRow(StringBuilder markup, RtfRow row, List<(int Start, int End, RtfCell Cell, string Content)> cells, List<int> edges, RtfRow first)
    {
        var column = ColumnOf(edges, cells[0].Start);
        markup.Append("<w:tr><w:trPr>");
        if (column > 0)
        {
            markup.Append($"""<w:gridBefore w:val="{column}"/>""");
        }

        var after = edges.Count - 1 - ColumnOf(edges, cells[^1].End);
        if (after > 0)
        {
            markup.Append($"""<w:gridAfter w:val="{after}"/>""");
        }

        if (row.KeepsWhole)
        {
            markup.Append("<w:cantSplit/>");
        }

        if (row.Height != 0)
        {
            markup.Append($"""<w:trHeight w:val="{Math.Abs(row.Height)}" w:hRule="{(row.Height < 0 ? "exact" : "atLeast")}"/>""");
        }

        if (row.Header)
        {
            markup.Append("<w:tblHeader/>");
        }

        markup.Append("</w:trPr>");
        var margins = MarginsOf(row);
        var isAsFirst = margins == MarginsOf(first);
        foreach (var (_, end, cell, content) in cells)
        {
            var next = Math.Max(ColumnOf(edges, end), column + 1);
            var (width, unit) = cell switch
            {
                {WidthKind: 1} => (0, "auto"),
                {WidthKind: 2, Width: > 0} => (cell.Width, "pct"),
                {WidthKind: 3, Width: > 0} when first.AutoFits => (cell.Width, "dxa"),
                _ => (edges[Math.Min(next, edges.Count - 1)] - edges[Math.Min(column, edges.Count - 1)], "dxa")
            };
            markup.Append($"""<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="{unit}"/>""");
            if (next - column > 1)
            {
                markup.Append($"""<w:gridSpan w:val="{next - column}"/>""");
            }

            column = next;
            if (cell.MergesDown || cell.MergedDown)
            {
                markup.Append($"""<w:vMerge w:val="{(cell.MergesDown ? "restart" : "continue")}"/>""");
            }

            markup.Append("<w:tcBorders>");
            look.AppendBorder(markup, "top", cell.Top, "nil");
            look.AppendBorder(markup, "left", cell.Left, "nil");
            look.AppendBorder(markup, "bottom", cell.Bottom, "nil");
            look.AppendBorder(markup, "right", cell.Right, "nil");
            look.AppendBorder(markup, "tl2br", cell.Falling);
            look.AppendBorder(markup, "tr2bl", cell.Rising);
            markup.Append("</w:tcBorders>");
            look.AppendShading(markup, cell.Shading);
            if (cell.NoWrap)
            {
                markup.Append("<w:noWrap/>");
            }

            AppendMargins(
                markup,
                "tcMar",
                (cell.TopMargin ?? Own(margins.Top), cell.LeftMargin ?? Own(margins.Left), cell.BottomMargin ?? Own(margins.Bottom), cell.RightMargin ?? Own(margins.Right)));
            if (cell.Direction != null)
            {
                markup.Append($"""<w:textDirection w:val="{cell.Direction}"/>""");
            }

            if (cell.Alignment != null)
            {
                markup.Append($"""<w:vAlign w:val="{cell.Alignment}"/>""");
            }

            markup.Append("</w:tcPr>").Append(content).Append("</w:tc>");
        }

        markup.Append("</w:tr>");

        int? Own(int? margin) =>
            isAsFirst ? null : margin;
    }

    static (int? Top, int? Left, int? Bottom, int? Right) MarginsOf(RtfRow row) =>
        (row.TopMargin ?? 0, row.LeftMargin ?? row.Gap, row.BottomMargin ?? 0, row.RightMargin ?? row.Gap);

    static void AppendMargins(StringBuilder markup, string name, (int? Top, int? Left, int? Bottom, int? Right) margins)
    {
        if (margins == default)
        {
            return;
        }

        markup.Append($"<w:{name}>");
        Append("top", margins.Top);
        Append("left", margins.Left);
        Append("bottom", margins.Bottom);
        Append("right", margins.Right);
        markup.Append($"</w:{name}>");

        void Append(string side, int? margin)
        {
            if (margin != null)
            {
                markup.Append($"""<w:{side} w:w="{margin}" w:type="dxa"/>""");
            }
        }
    }

    // A row's cells where they stand: those merged into the one before them are part of it, and what is in them is
    // not printed. What is in more cells than the row says it has goes in the last that it has, and one that says
    // nothing of its cells has them all alike.
    static List<(int Start, int End, RtfCell Cell, string Content)> Laid(RtfRow row, List<string> contents)
    {
        const int width = 1440;
        var cells = new List<(int Start, int End, RtfCell Cell, string Content)>(contents.Count);
        var start = row.Left;
        var count = row.Cells.Count == 0 ? Math.Min(contents.Count, RtfRow.MaxCells) : row.Cells.Count;
        for (var i = 0; i < contents.Count; i++)
        {
            if (i >= count)
            {
                cells[^1] = cells[^1] with
                {
                    Content = string.Concat([cells[^1].Content, .. contents[i..]])
                };
                break;
            }

            var cell = i < row.Cells.Count ? row.Cells[i] : new() {End = row.Left + (i + 1) * width};
            var end = Math.Max(cell.End, start + 1);
            if (cell.MergedAcross &&
                cells.Count > 0)
            {
                cells[^1] = cells[^1] with
                {
                    End = end
                };
            }
            else
            {
                cells.Add((start, end, cell, contents[i]));
            }

            start = end;
        }

        return cells;
    }

    // Where the columns of a table's grid start and end: wherever a cell of any row does. Rows that line up with no
    // other are brought to the nearest of coarser steps until the grid is one that can be laid out.
    static List<int> EdgesOf(IEnumerable<int> ends)
    {
        const int most = 256;
        var edges = ends.Distinct().Order().ToList();
        for (var step = 5; edges.Count > most; step *= 2)
        {
            edges = [.. edges.Select(_ => (int) Math.Round((double) _ / step) * step).Distinct()];
        }

        if (edges.Count == 1)
        {
            edges.Add(edges[0] + 1);
        }

        return edges;
    }

    // The widths of the columns between the edges. In a table that fits what is in it they are those its cells are said
    // to have: where the cells end is how it came out when it was written, on a page of another size as it may be.
    static int[] ColumnsOf(IEnumerable<(int Start, int End, RtfCell Cell, string Content)> cells, List<int> edges, bool autoFits)
    {
        var widths = new int[edges.Count - 1];
        for (var i = 0; i < widths.Length; i++)
        {
            widths[i] = edges[i + 1] - edges[i];
        }

        if (!autoFits)
        {
            return widths;
        }

        foreach (var (start, end, cell, _) in cells)
        {
            var column = ColumnOf(edges, start);
            if (cell is {WidthKind: 3, Width: > 0} &&
                ColumnOf(edges, end) == column + 1)
            {
                widths[column] = cell.Width;
            }
        }

        return widths;
    }

    // The nearest edge to a place in a table
    static int ColumnOf(List<int> edges, int place)
    {
        var index = edges.BinarySearch(place);
        if (index >= 0)
        {
            return index;
        }

        index = ~index;
        if (index == 0)
        {
            return 0;
        }

        return index == edges.Count || place - edges[index - 1] <= edges[index] - place ? index - 1 : index;
    }
}
