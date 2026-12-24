using AngleSharp.Html.Dom;

/// <summary>
/// Parses HTML content embedded in DOCX via AltChunk.
/// </summary>
sealed partial class HtmlParser
{
    readonly HtmlTextDefaults defaults;

    readonly HtmlStyles styles;

    HtmlParser(HtmlTextDefaults defaults, HtmlStyles styles)
    {
        this.defaults = defaults;
        this.styles = styles;
    }

    /// <summary>
    /// What a paragraph, a heading and a list item start from: single line spacing. The model's own default
    /// multiple is 1.08, Word's for a document with no styles, and these are set on their font's own line
    /// (<see cref="HtmlTextDefaults.FontSizePoints"/> has the probe: list items 14.4pt apart at 12pt, and a
    /// two-line paragraph's baselines 13.8pt, Times New Roman's own).
    /// </summary>
    static ParagraphProperties BlockProperties { get; } = new()
    {
        LineSpacingMultiplier = 1.0
    };

    public static List<DocumentElement> Parse(string html) =>
        Parse(html, "Times New Roman");

    // AngleSharp's parser is reusable (each ParseDocument call builds its own context);
    // constructing one per Parse call re-created its options and factories every time.
    static readonly AngleSharp.Html.Parser.HtmlParser angleSharpParser = new();

    // CSS pixels to points, for the HTML attributes that count pixels (img width/height,
    // cellpadding, border).
    const double pixelsToPoints = HtmlLength.PixelsToPoints;

    // A table's cellpadding and cellspacing attributes are the pixels Word does not take at 0.75pt;
    // HTML's defaults for them, 1px and 2px, it does (ParseTable).
    const double tableAttributePixelsToPoints = 0.6;

    // The grey Word rules a legacy border="n" table with. Measured off a Word probe at 150 DPI:
    // each rule lays 120 units of ink over two anti-aliased pixel rows, which at 0.75pt is a solid
    // value of ~B2. Not black — that is a browser's rendering of the attribute, not Word's.
    const string htmlTableBorderColor = "B2B2B2";

    public static List<DocumentElement> Parse(string html, string defaultFontFamily) =>
        Parse(html, HtmlTextDefaults.Of(defaultFontFamily));

    // underBlock: whether the HTML goes in under something else, which its first paragraph keeps its distance
    // from. endsCell: whether a cell of the document it goes into ends in it.
    public static List<DocumentElement> Parse(string html, HtmlTextDefaults defaults, bool underBlock = false, bool endsCell = false) =>
        Parse(ReadPage(html), defaults, underBlock, endsCell);

    /// <summary>A page's elements, for what has to change them before they are parsed.</summary>
    public static IHtmlDocument ReadPage(string html) =>
        angleSharpParser.ParseDocument(html);

    public static List<DocumentElement> Parse(IHtmlDocument page, HtmlTextDefaults defaults, bool underBlock = false, bool endsCell = false)
    {
        if (page.Body is not { } body)
        {
            return [];
        }

        // Before anything is taken out of the page, its <style>s among them.
        var styles = new HtmlStyles(page);
        HtmlHiddenElements.Remove(body, styles);
        return new HtmlParser(defaults, styles).ReadBody(body, underBlock, endsCell);
    }

    // The page's own element is read as a <div> is, but that Word paints nothing behind it and draws nothing round it.
    List<DocumentElement> ReadBody(IElement body, bool underBlock, bool endsCell)
    {
        var loose = LooseFlow();
        if (body.ParentElement is { } page)
        {
            loose = PartFlow(page, StyleOf(page), StyleOf(page).Alignment, loose);
        }

        var blocks = new HtmlBlocks();
        ReadContainer(
            body,
            ContainerFlow(body, StyleOf(body), loose) with
            {
                Shading = null,
                Box = null
            },
            loose,
            blocks);
        return Ended(blocks, underBlock, endsCell);
    }

    // What CSS says of an element.
    HtmlStyle StyleOf(IElement element) => styles.Of(element);

    /// <summary>
    /// Async version of Parse. Currently delegates to the sync implementation,
    /// but will support async image fetching in the future.
    /// </summary>
    public static Task<List<DocumentElement>> Parse(string html, Cancel cancel) =>
        Parse(html, "Times New Roman", cancel);

    public static Task<List<DocumentElement>> Parse(string html, string defaultFontFamily, Cancel cancel)
    {
        cancel.ThrowIfCancellationRequested();
        return Task.FromResult(Parse(html, defaultFontFamily));
    }

    // A link is blue and underlined whatever is around it, and its own style is over that, as in Word's
    // import (2026-12-24: a red span's link is blue, one whose style is green and undecorated is that). An
    // <a> that goes nowhere, the target of a link, is text.
    static RunProperties AnchorLook(IElement anchor, RunProperties outer)
    {
        if (!anchor.HasAttribute("href"))
        {
            return outer;
        }

        return outer with
        {
            ColorHex = "0000FF",
            Underline = true
        };
    }

    // Where a link goes, null for one the exporters would not write (javascript: and the like). White space
    // around an address is not of it.
    static string? LinkTarget(IElement anchor)
    {
        var address = anchor.GetAttribute("href")?.Trim();
        if (string.IsNullOrEmpty(address) ||
            !DocumentExportHelpers.IsSafeLink(address))
        {
            return null;
        }

        return address;
    }

    // What a <font> says of its text, but for its size.
    static RunProperties FontElementLook(IElement element, RunProperties look)
    {
        if (HtmlDeclarations.Family(element.GetAttribute("face")) is { } face)
        {
            look = look with
            {
                FontFamily = face
            };
        }

        if (AttributeColor(element.GetAttribute("color")) is { } color)
        {
            look = look with
            {
                ColorHex = color
            };
        }

        return look;
    }

    // A signed size is that many from the third of the seven, whatever is around it: Word sets a +1 at 13.5pt in 12pt
    // text, in 24pt text and in a <font size="5"> alike.
    static double? FontElementSize(IElement element)
    {
        if (AttributeInteger(element, "size") is not { } size)
        {
            return null;
        }

        var isRelative = element.GetAttribute("size").AsSpan().TrimStart() is ['+' or '-', ..];
        return HtmlLength.FontElementSize(isRelative ? Math.Clamp(size, -7, 7) + 3 : size);
    }

    void ReadTable(IElement tableElement, HtmlFlow flow, HtmlBlocks blocks)
    {
        // A table past the depth is read as the lines its cells hold.
        if (tableDepth == maxTableDepth)
        {
            ReadNodes(tableElement.ChildNodes, flow, blocks);
            EndLine(flow, blocks);
            return;
        }

        tableDepth++;
        var table = ParseTable(tableElement, flow);
        tableDepth--;
        if (table != null)
        {
            blocks.Read.Add(
                new()
                {
                    Element = table,
                    Top = 0,
                    Bottom = 0
                });
        }
    }

    /// <summary>
    /// What a table's cells are read in, before the table, the group of rows, the row and the cell say what they do of
    /// their text (<see cref="PartFlow"/>). Nothing the elements around the table say of theirs reaches it, a table's
    /// own cell around it no more than another (2026-12-24: a cell of a table in a centred, blue, 20pt div is plain),
    /// but for what a style sheet says of <c>body</c> (<see cref="HtmlStyles.Body"/>).
    ///
    /// A cell made of <c>&lt;p&gt;</c>s and <c>&lt;div&gt;</c>s is a paragraph to each (_probe_cellblocks,
    /// 2026-11-01, at 24pt): a <c>&lt;div&gt;</c> is a cell paragraph as the cell's own text is, and a
    /// <c>&lt;p&gt;</c> a body one, in the body's Times New Roman on a single line with its 14pt after — except
    /// the last's, as Word's auto spacing stops at the cell's edge (two <c>&lt;p&gt;</c>s: a 69.1pt cell, 41.67pt
    /// between baselines; two <c>&lt;div&gt;</c>s: 83.5pt and 42.0).
    ///
    /// A cell's own paragraph is Word's Normal: a 278/240 line with 8pt after it. Read off Word's XPS
    /// (_probe_cellsize, cellpadding 0): every cell holds 8.0 to 8.3pt more than its lines at 12, 24 and 36pt text
    /// and at two lines alike — space after the paragraph, not a taller line. _probe_cellpitch (eight-row
    /// borderless tables of Aptos at 12, 24 and 48pt) stands its rows 24.96, 41.96 and 75.89pt apart: 8pt and
    /// 1.414 of the size, which is Aptos's 1.2207 line at 278/240 to 0.02pt, where 1.15 falls 0.75% short. (A row
    /// whose bottom margin a cell's CSS margin deepens takes it out of that, in ParseTable.)
    /// </summary>
    HtmlFlow TableFlow(IElement tableElement, HtmlFlow around) =>
        PartFlow(
            tableElement,
            styles.Body,
            styles.Body.Alignment,
            new()
            {
                Text = defaults.Cell,
                // What is said of the text of a cell a <p> takes too, over the look of its own.
                Block = defaults.Cell with
                {
                    FontFamily = defaults.Text.FontFamily,
                    FontSizePoints = defaults.Text.FontSizePoints,
                    ColorHex = defaults.Text.ColorHex
                },
                Line = defaults.CellParagraph,
                Top = defaults.CellParagraph.SpacingBeforePoints,
                Bottom = defaults.CellParagraph.SpacingAfterPoints,
                IsLoose = true,
                Link = around.Link,
                KeepsWhitespace = around.KeepsWhitespace
            });

    // What a table or a part of one makes of the text around it in the table, as any other element would: a
    // <td style="font-size:36pt"> sets its text at 36pt in Word (_probe_cellsize), and 50% in a table of 200% at 12
    // (2026-12-24). Its background is the part's own fill, not run shading.
    static HtmlFlow PartFlow(IElement element, HtmlStyle style, TextAlignment? alignment, HtmlFlow flow) =>
        ParagraphFlow(style, alignment ?? flow.Alignment, CharacterFlow(element, style, flow));

    TableElement? ParseTable(IElement tableElement, HtmlFlow flow)
    {
        var rows = new List<TableRow>();

        var tableStyle = StyleOf(tableElement);
        // Where its style stands the text is its cells', and where its align does is the table's own place.
        var tableFlow = PartFlow(tableElement, tableStyle, tableStyle.Alignment, TableFlow(tableElement, flow));
        var tableFontSize = tableFlow.FontSize;

        // A table's width, by attribute or CSS alike, is its whole box, whatever its cells are padded by and
        // however far they stand apart: Word draws one of 400 pixels 300pt wide. A share is of the text column
        // and what the table hangs out by at each end (WidthOverhangPoints): 100%, 80% and 50% on a 451.3pt
        // column are 457.3, 365.9 and 228.7pt.
        var (preferredWidthPoints, widthFraction) = DeclaredWidth(tableElement, tableStyle);

        // The cellpadding attribute counts CSS pixels, at a rate of its own: 0.6pt a pixel, a side, not the 0.75
        // every other pixel takes. Read off Word's XPS (_probe_cellpad, two-row bordered tables at cellpadding
        // 0 / 10 / 20 / 40) the row pitch is 26.52 / 38.55 / 50.52 / 74.52pt, 1.2pt per pixel, the cell text drops
        // 6 / 12 / 24pt below the table's top, and the second column moves 12pt per 10px. A full-width table takes
        // the rate vertically too — its rows are what html_complex's 35pt pitch is made of — but not
        // horizontally: with a fixed total width the padding drives the COLUMN distribution, so correcting the
        // padding alone moves every column away from Word (html_complex: the correct 6pt padding measured +0.015
        // AE per backend against 8pt). The pixel rule and the column distribution have to land together.
        //
        // A table that sets no padding, by attribute or CSS, takes HTML's default of 1px. Read off Word's XPS
        // (_probe_htmltabledefaults, 2026-10-30): borderless rows of 12pt text stand 26.42pt apart at
        // cellspacing=0 and 25.02pt with cellpadding=0 as well, and 28.02 / 26.62 with the default spacing;
        // html_table's rows stood 1.7pt short of Word's with none.
        //
        // The defaults convert at 0.75pt a pixel where the attributes take 0.6. Read off Word's XPS over 20-row
        // tables (_probe_htmlrows, 2026-10-31), the borderless rows stand 24.99pt apart with both at 0;
        // cellpadding 1 / 2 / 4 adds 1.21 / 2.41 / 4.80 and cellspacing 1 / 4 / 10 adds 0.61 / 2.40 / 6.00, but
        // the default padding adds 1.50 and the default spacing 1.51. At 0.6 throughout html_table's rows stood
        // 0.5pt short.
        //
        // A side the table's CSS pads, at 0.75pt a pixel as a cell's own is, is over the attribute: Word pads
        // `cellpadding="5"` with `padding-left: 40px; padding-top: 80px` by 30 and 60pt there and by 3 on the
        // other two.
        double? cellPaddingPixels = null;
        var cellpadding = tableElement.GetAttribute("cellpadding");
        if (!string.IsNullOrEmpty(cellpadding) &&
            double.TryParse(cellpadding, out var padding))
        {
            cellPaddingPixels = padding;
        }

        var verticalPadding = cellPaddingPixels * tableAttributePixelsToPoints ?? pixelsToPoints;
        var sidePadding = widthFraction is 1 ? cellPaddingPixels ?? pixelsToPoints : verticalPadding;
        var defaultCellPadding = new CellSpacing(
            tableStyle.Padding(HtmlSide.Top, tableFontSize) ?? verticalPadding,
            tableStyle.Padding(HtmlSide.Right, tableFontSize) ?? sidePadding,
            tableStyle.Padding(HtmlSide.Bottom, tableFontSize) ?? verticalPadding,
            tableStyle.Padding(HtmlSide.Left, tableFontSize) ?? sidePadding);

        // No border attribute means NO rules — an HTML table is borderless unless it asks for
        // borders, and Word honours that. Probed with a filled table carrying no `border`: the cell
        // fills render with the usual cellspacing gaps between them and not one rule is drawn,
        // grey or otherwise. Defaulting to CellBorders.All drew an outer box around every
        // borderless HTML table (`html_table`).
        var defaultBorders = new CellBorders();
        var borderWidthPoints = 0.0;
        var hasBorderAttribute = false;
        var borderAttribute = tableElement.GetAttribute("border");
        if (!string.IsNullOrEmpty(borderAttribute) &&
            double.TryParse(borderAttribute, out var borderWidth))
        {
            if (borderWidth > 0)
            {
                var borderPt = borderWidth * pixelsToPoints;
                borderWidthPoints = borderPt;
                hasBorderAttribute = true;
                var edge = new BorderEdge
                {
                    IsVisible = true,
                    WidthPoints = borderPt,
                    ColorHex = htmlTableBorderColor
                };
                defaultBorders = new()
                {
                    Top = edge,
                    Right = edge,
                    Bottom = edge,
                    Left = edge
                };
            }
            else
            {
                defaultBorders = new();
            }
        }

        // HTML cellspacing (HTML4 §11.3.3, default 2 CSS px) is the visible gap between cell
        // boxes. Word's import maps it onto the DETACHED border model, where the stored
        // w:tblCellSpacing is HALF the gap (every drawn gap is 2 × spacing). Probed with the
        // `border` amplified to 8px and cellspacing at absent/0/12 (`_probe_htmlborders`,
        // measured at 150 DPI): a colored header row renders as SEPARATE per-cell boxes —
        // fills split by a white gap of exactly the cellspacing (3 device px at the default,
        // 18 at cellspacing=12) — with every cell carrying its own 1-CSS-px grey rule on all
        // four edges, while the `border` attribute's width draws only on the table FRAME.
        // `border-collapse: collapse` (or cellspacing=0) collapses the boxes: the fills abut
        // and the rules become shared inside edges.
        var cellSpacingPixels = 2.0;
        var cellSpacingDeclared = false;
        var cellspacingAttribute = tableElement.GetAttribute("cellspacing");
        if (!string.IsNullOrEmpty(cellspacingAttribute) &&
            double.TryParse(cellspacingAttribute, out var spacingPx))
        {
            cellSpacingPixels = Math.Max(0, spacingPx);
            cellSpacingDeclared = true;
        }

        // A side its style says nothing of keeps the attribute's.
        if (tableStyle.Borders(tableFontSize) is { } styledBorders)
        {
            defaultBorders = styledBorders.Over(defaultBorders);
            borderWidthPoints = defaultBorders.Left.IsVisible ? defaultBorders.Left.WidthPoints : 0;
        }

        if (tableStyle[HtmlProperty.BorderCollapse] == "collapse")
        {
            cellSpacingPixels = 0;
        }

        var cellSpacingPoints = cellSpacingPixels * (cellSpacingDeclared ? tableAttributePixelsToPoints : pixelsToPoints) / 2;

        // The per-cell chrome of a `border` table (probe above): with detached spacing every
        // cell is its own box ruled 1 CSS px grey on all four edges; collapsed, the same rule
        // becomes the shared inside edges instead. CSS-shorthand borders keep the old
        // frame-only footing — the probe covered the attribute form.
        var cellRule = new BorderEdge
        {
            IsVisible = true,
            WidthPoints = pixelsToPoints,
            ColorHex = htmlTableBorderColor
        };
        var cellBoxBorders = hasBorderAttribute &&
                             cellSpacingPixels > 0
            ? new CellBorders
            {
                Top = cellRule,
                Right = cellRule,
                Bottom = cellRule,
                Left = cellRule
            }
            : null;
        var insideRule = hasBorderAttribute &&
                         cellSpacingPixels <= 0
            ? cellRule
            : null;

        // A table framed by CSS keeps the room of that rule round each detached cell
        // (DetachedCellRule) but draws none: html_css_margin_padding's `border: 1px solid` table
        // stands 127px at 150 dpi in Word, its cell's padding, spacing and a 1 CSS px rule each
        // side, with no box round the cell. Left to the detached cascade the cells drew the frame.
        var frameOnlyCellBorders = !hasBorderAttribute &&
                                   cellSpacingPixels > 0 &&
                                   defaultBorders.HasAnyBorder
            ? new CellBorders()
            : null;

        var cellChrome = cellBoxBorders ?? frameOnlyCellBorders;

        // Track active rowspans: column index -> remaining rows
        var activeRowspans = new Dictionary<int, int>();

        // The first row's first cell's own left padding, which the table hangs into the margin by.
        double? firstCellPaddingLeft = null;
        var firstRow = true;

        // The table's own fill is behind its cells and shows between them too, out to its frame.
        var tableFill = FillOf(tableElement, tableStyle);
        var gapFill = cellSpacingPoints > 0 ? tableFill : null;
        // (A cell of a table in a <div> of 60px lines is on Normal's line in Word, and on a single one where loose text
        // with a line-height is the last thing before the cell, inside the <div> or not, which is no rule of what holds
        // what and is not followed.)
        var captions = ReadCaptions(tableElement, tableStyle, tableFlow);

        foreach (var tr in DirectRows(tableElement))
        {
            var cells = new List<TableCell>();
            List<List<DocumentElement>> rowContents = [];
            var rowMarginBottom = 0.0;
            var newRowspans = new Dictionary<int, int>();
            var colIndex = 0;

            // Row-level style cascades onto the row's cells: <tr style="background-color: ...;
            // color: ..."> is how HTML tables paint header fills and zebra striping. A fill on the group the row
            // is in, a <tbody>'s, Word takes no notice of; every browser paints it.
            var rowStyle = StyleOf(tr);
            var group = tr.ParentElement is {LocalName: not "table"} parent ? parent : null;
            var groupStyle = group == null ? HtmlStyle.None : StyleOf(group);
            var rowBackgroundColor = FillOf(tr, rowStyle) ?? (group == null ? null : FillOf(group, groupStyle)) ?? tableFill;
            var groupFlow = group == null ? tableFlow : PartFlow(group, groupStyle, AlignmentOf(group, groupStyle), tableFlow);
            var rowFlow = PartFlow(tr, rowStyle, AlignmentOf(tr, rowStyle), groupFlow);

            // A cell stands its text where its own vertical-align or valign says, else where its row's
            // does, else in the middle, as a browser does: Word's import keeps all three
            // (_probe_valign, 2026-11-01, beside a six-line cell — "baseline" stands at the top). A row
            // is at least as tall as a height on it or on any of its cells, a CSS one at 0.75pt a
            // pixel and the attribute at the table attributes' 0.6 (_probe_rowheight2: a cell's fill
            // stood 76.3 and 226.6pt at 100 and 300px through `style`, 61.4 and 181.4pt through
            // `height`). The fill is the height and 1.3pt more, where the engine sets the spacing's
            // gaps inside a row: the row is the height and four of the half-spacings Word keeps.
            var rowVerticalAlignment = VerticalAlignmentOf(rowStyle[HtmlProperty.VerticalAlign] ?? tr.GetAttribute("valign"));
            var rowHeight = Taller(AttributeHeight(tr), CssHeight(rowStyle));

            foreach (var cell in tr.Children)
            {
                if (!cell.TagName.Equals("td", StringComparison.OrdinalIgnoreCase) &&
                    !cell.TagName.Equals("th", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                // Insert Continue cells for active rowspans
                while (activeRowspans.ContainsKey(colIndex))
                {
                    cells.Add(
                        new()
                        {
                            Content = [],
                            Properties = new()
                            {
                                VerticalMerge = VerticalMergeType.Continue
                            }
                        });
                    colIndex++;
                }

                var cellStyle = StyleOf(cell);
                var cellBgColor = FillOf(cell, cellStyle) ?? rowBackgroundColor;
                // A cell's text stands where its own style or align says, else where what is around it in the
                // table does. A header cell that is told nothing itself is bold and centred whatever that says
                // (2026-12-24, an align and a text-align on the row, the body and the table alike): html_table's
                // three <th>s each stand 18px in from where a left-aligned cell starts.
                var cellAlignment = AlignmentOf(cell, cellStyle);
                var cellFlow = rowFlow;
                if (cell.LocalName == "th")
                {
                    cellAlignment ??= TextAlignment.Center;
                    cellFlow = rowFlow with
                    {
                        Text = rowFlow.Text with
                        {
                            Bold = true
                        },
                        Block = rowFlow.Block with
                        {
                            Bold = true
                        }
                    };
                }

                cellFlow = PartFlow(cell, cellStyle, cellAlignment, cellFlow);
                var cellFontSize = cellFlow.FontSize;
                var cellVerticalAlignment = VerticalAlignmentOf(cellStyle[HtmlProperty.VerticalAlign] ?? cell.GetAttribute("valign"));
                rowHeight = Taller(rowHeight, Taller(AttributeHeight(cell), CssHeight(cellStyle)));

                // CSS cell padding becomes the cell's margins at 0.75pt a pixel (_probe_pad: 40px of
                // top padding dropped the text 30pt, 80px 60pt), unlike the table's cellpadding, which
                // the sides it says nothing of keep.
                var cellPadding = cellStyle.CellPadding(defaultCellPadding, cellFontSize);
                if (firstRow &&
                    cells.Count == 0)
                {
                    firstCellPaddingLeft = cellPadding?.Left;
                }

                // A cell's CSS margin is more of its margins, at 0.75pt a pixel: Word sets the
                // text in by the margin and the padding together and leaves the cell's box where
                // its neighbours' are, and a row's cells share the top and bottom as they share
                // any cell margin (TableLayout.GetEffectivePadding). html_table_cell_margin_css's
                // `margin: 10px; padding: 5px` cell has its text 25px in from its border at 150
                // dpi, its `margin-left: 20px` cell 35px, and both cells of its `margin-top: 15px`
                // row their text 40px under the row's top. Read as a gap outside the border, in
                // pixels as points, the boxes stood apart and the text 1px in.
                if (cellStyle.CellMargin(cellFontSize) is { } margin)
                {
                    var below = cellPadding ?? defaultCellPadding;
                    cellPadding = below with
                    {
                        Top = below.Top + margin.Top,
                        Right = below.Right + margin.Right,
                        Bottom = below.Bottom + margin.Bottom,
                        Left = below.Left + margin.Left
                    };
                    rowMarginBottom = Math.Max(rowMarginBottom, cellPadding.Bottom);
                }

                var (cellWidthPoints, cellWidthFraction) = DeclaredWidth(cell, cellStyle);

                // Handle colspan
                var gridSpan = 1;
                var colspanAttribute = cell.GetAttribute("colspan");
                if (!string.IsNullOrEmpty(colspanAttribute) &&
                    int.TryParse(colspanAttribute, out var cs) &&
                    cs > 1)
                {
                    // Ceiling the span as the DOCX path does: an unbounded colspan flows through
                    // GetColumnCount into float[colCount] allocations, so a crafted value would
                    // exhaust memory. 1000 sits far above any real table.
                    gridSpan = Math.Min(cs, 1000);
                }

                // Handle rowspan
                var verticalMerge = VerticalMergeType.None;
                var rowspanAttribute = cell.GetAttribute("rowspan");
                if (!string.IsNullOrEmpty(rowspanAttribute) &&
                    int.TryParse(rowspanAttribute, out var rs) &&
                    rs > 1)
                {
                    verticalMerge = VerticalMergeType.Restart;
                    newRowspans[colIndex] = rs - 1;
                }

                var cellElements = ReadContent(
                    cell,
                    cellFlow,
                    underBlock: false,
                    endsCell: true);
                rowContents.Add(cellElements);

                cells.Add(
                    new()
                    {
                        Content = cellElements,
                        Properties = new()
                        {
                            Padding = cellPadding,
                            BackgroundColorHex = cellBgColor,
                            GapColorHex = gapFill,
                            GridSpan = gridSpan,
                            VerticalMerge = verticalMerge,
                            WidthPoints = cellWidthPoints,
                            WidthFraction = cellWidthFraction,
                            // A cell's own CSS border becomes its w:tcBorders, over the table's chrome a side
                            // at a time — Word's import maps it with the same width law as paragraph borders
                            // (probed 2026-08-24: 8px → w:sz 48, 2px gray → w:sz 12 color 808080), and writes
                            // the sides it says nothing of not at all (2026-12-24).
                            Borders = cellStyle.Borders(cellFontSize)?.Over(cellChrome) ?? cellChrome,
                            VerticalAlignment = cellVerticalAlignment ?? rowVerticalAlignment ?? CellVerticalAlignment.Center
                        }
                    });

                colIndex += gridSpan;
            }

            // Insert trailing Continue cells for active rowspans
            while (activeRowspans.ContainsKey(colIndex))
            {
                cells.Add(
                    new()
                    {
                        Content = [],
                        Properties = new()
                        {
                            VerticalMerge = VerticalMergeType.Continue
                        }
                    });
                colIndex++;
            }

            // Update active rowspans for next row
            var nextRowspans = new Dictionary<int, int>();
            foreach (var kvp in activeRowspans)
            {
                var remaining = kvp.Value - 1;
                if (remaining > 0)
                {
                    nextRowspans[kvp.Key] = remaining;
                }
            }

            foreach (var kvp in newRowspans)
            {
                nextRowspans[kvp.Key] = kvp.Value;
            }

            activeRowspans = nextRowspans;

            // The 8pt under a cell's text is the room a deeper bottom margin takes first: both rows of
            // html_table_cell_margin_css, whose bottom margins a CSS margin deepens by 7.5 and 11.25pt,
            // stand 42.7 and 43.7pt in Word, their text and margins with nothing more; kept, the rows
            // stood 8pt taller.
            // Only a margin's depth is known to: a padding's is unprobed.
            var plainBottom = defaultCellPadding.Bottom;
            if (rowMarginBottom > plainBottom)
            {
                var plainAfter = defaults.CellParagraph.SpacingAfterPoints;
                var after = Math.Max(0, plainAfter - (rowMarginBottom - plainBottom));
                foreach (var content in rowContents)
                {
                    for (var index = 0; index < content.Count; index++)
                    {
                        if (content[index] is ParagraphElement paragraph &&
                            paragraph.Properties.SpacingAfterPoints.Equals(plainAfter))
                        {
                            content[index] = new ParagraphElement
                            {
                                Properties = paragraph.Properties with
                                {
                                    SpacingAfterPoints = after
                                },
                                Runs = paragraph.Runs
                            };
                        }
                    }
                }
            }

            if (cells.Count > 0)
            {
                rows.Add(
                    new()
                    {
                        Cells = cells,
                        HeightPoints = rowHeight + 2 * cellSpacingPixels * (cellSpacingDeclared ? tableAttributePixelsToPoints : pixelsToPoints)
                    });
                firstRow = false;
            }
        }

        rows = WithSpacingInWidths(rows, cellSpacingPoints);
        rows = WithCaptions(rows, captions);
        if (rows.Count == 0)
        {
            return null;
        }

        // Word aligns an imported table's CELL TEXT with the text margin, not its frame, so the
        // table is outdented by everything sitting left of that text: the cell padding and the
        // border. Probed against Word at 150 DPI (three tables in one document, differing only in
        // these values): the first glyph lands at x=152 for cellpadding 0, cellpadding 15 and
        // border=3 alike, while the frame moves to 144, 125 and 137 to suit; a frame anchored at
        // the margin puts cell text up to 30px right of Word's.
        //
        // Detached spacing insets the outer cell's box by 2 × spacing from the frame, and the
        // text-at-the-margin rule above covers everything left of the cell text — so the
        // spacing inset joins the outdent.
        // A first cell with its own left padding hangs the table by that instead: _probe_pad's 40px
        // left padding put the table's edge 33pt left of the margin and its text on the margin.
        // A table that fills its container hangs the same way and runs as far past the right margin
        // (WidthOverhangPoints), its cell text spanning the text column: html_css_alignment's
        // width:100% border=1 table puts "Top aligned" on the margin, its frame 3.75pt left of it
        // (Word's render, 2026-11-29), where a frame on the margin put the text 8px right.
        // A table in a cell hangs out by nothing: its frame stands where the cell's text does, its own text
        // 3.6pt further in (2026-12-24).
        var leftInset = tableDepth > 1
            ? 0
            : (firstCellPaddingLeft ?? defaultCellPadding.Left) + borderWidthPoints + 2 * cellSpacingPoints;

        return new()
        {
            Rows = rows,
            Properties = new()
            {
                DefaultBorders = defaultBorders,
                DefaultCellPadding = defaultCellPadding,
                Alignment = TableAlignment(tableElement, flow),
                IndentPoints = flow.Indent + (tableStyle.Margin(HtmlSide.Left, tableFontSize) ?? 0) - leftInset,
                WidthOverhangPoints = widthFraction == null ? 0 : 2 * leftInset,
                PreferredWidthPoints = preferredWidthPoints,
                FillContainer = widthFraction != null,
                PreferredWidthFraction = widthFraction is 1 ? null : widthFraction,
                CellSpacingPoints = cellSpacingPoints,
                DetachedCellRule = defaultBorders.HasAnyBorder ? cellRule : BorderEdge.None,
                InsideHorizontalBorder = insideRule,
                InsideVerticalBorder = insideRule
            }
        };
    }

    // A table stands where its align says, else where the text around it does: Word centres one in a <center>, in a
    // <div> whose text is centred by align or by style, and in a cell that is (2026-12-24). An align of left or
    // right it floats too, with the text after the table beside it; Morph sets that text below it.
    static TextAlignment TableAlignment(IElement tableElement, HtmlFlow flow) =>
        (AttributeAlignment(tableElement) ?? flow.Alignment) switch
        {
            TextAlignment.Center => TextAlignment.Center,
            TextAlignment.Right => TextAlignment.Right,
            _ => TextAlignment.Left
        };

    // Direct structural rows only: QuerySelectorAll("tr") also matched the rows of NESTED
    // tables, duplicating their content into the outer table. Rows sit either directly under
    // the table element or under its thead/tbody/tfoot sections.
    static IEnumerable<IElement> DirectRows(IElement tableElement)
    {
        foreach (var child in tableElement.Children)
        {
            if (child.LocalName == "tr")
            {
                yield return child;
            }
            else if (child.LocalName is "thead" or "tbody" or "tfoot")
            {
                foreach (var row in child.Children)
                {
                    if (row.LocalName == "tr")
                    {
                        yield return row;
                    }
                }
            }
        }
    }

    // Word's own heading sizes for HTML, not a browser's em multiples: an h3 that fits the measure
    // at 13.5pt but would wrap at 14 stays on one line, and h5 and h6 are drawn on 10pt's and 7.5pt's
    // ems (_probe_htmlheadings2, 2026-10-30).
    static double GetHeadingFontSize(int level) => level switch
    {
        1 => 24,
        2 => 18,
        3 => 13.5,
        4 => 12,
        5 => 10,
        6 => 7.5,
        _ => 12
    };

    // The full CSS named-colour set (CSS Color Level 4). Only ten were present before, so any
    // other name (darkblue, lightgray, teal, …) fell through NormalizeColor to null and was
    // dropped — text rendered black, background bands vanished. "transparent" is deliberately
    // absent: returning null there yields no fill, which is the correct outcome for a background.
    static readonly Dictionary<string, string> namedColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["aliceblue"] = "F0F8FF",
        ["antiquewhite"] = "FAEBD7",
        ["aqua"] = "00FFFF",
        ["aquamarine"] = "7FFFD4",
        ["azure"] = "F0FFFF",
        ["beige"] = "F5F5DC",
        ["bisque"] = "FFE4C4",
        ["black"] = "000000",
        ["blanchedalmond"] = "FFEBCD",
        ["blue"] = "0000FF",
        ["blueviolet"] = "8A2BE2",
        ["brown"] = "A52A2A",
        ["burlywood"] = "DEB887",
        ["cadetblue"] = "5F9EA0",
        ["chartreuse"] = "7FFF00",
        ["chocolate"] = "D2691E",
        ["coral"] = "FF7F50",
        ["cornflowerblue"] = "6495ED",
        ["cornsilk"] = "FFF8DC",
        ["crimson"] = "DC143C",
        ["cyan"] = "00FFFF",
        ["darkblue"] = "00008B",
        ["darkcyan"] = "008B8B",
        ["darkgoldenrod"] = "B8860B",
        ["darkgray"] = "A9A9A9",
        ["darkgreen"] = "006400",
        ["darkgrey"] = "A9A9A9",
        ["darkkhaki"] = "BDB76B",
        ["darkmagenta"] = "8B008B",
        ["darkolivegreen"] = "556B2F",
        ["darkorange"] = "FF8C00",
        ["darkorchid"] = "9932CC",
        ["darkred"] = "8B0000",
        ["darksalmon"] = "E9967A",
        ["darkseagreen"] = "8FBC8F",
        ["darkslateblue"] = "483D8B",
        ["darkslategray"] = "2F4F4F",
        ["darkslategrey"] = "2F4F4F",
        ["darkturquoise"] = "00CED1",
        ["darkviolet"] = "9400D3",
        ["deeppink"] = "FF1493",
        ["deepskyblue"] = "00BFFF",
        ["dimgray"] = "696969",
        ["dimgrey"] = "696969",
        ["dodgerblue"] = "1E90FF",
        ["firebrick"] = "B22222",
        ["floralwhite"] = "FFFAF0",
        ["forestgreen"] = "228B22",
        ["fuchsia"] = "FF00FF",
        ["gainsboro"] = "DCDCDC",
        ["ghostwhite"] = "F8F8FF",
        ["gold"] = "FFD700",
        ["goldenrod"] = "DAA520",
        ["gray"] = "808080",
        ["green"] = "008000",
        ["greenyellow"] = "ADFF2F",
        ["grey"] = "808080",
        ["honeydew"] = "F0FFF0",
        ["hotpink"] = "FF69B4",
        ["indianred"] = "CD5C5C",
        ["indigo"] = "4B0082",
        ["ivory"] = "FFFFF0",
        ["khaki"] = "F0E68C",
        ["lavender"] = "E6E6FA",
        ["lavenderblush"] = "FFF0F5",
        ["lawngreen"] = "7CFC00",
        ["lemonchiffon"] = "FFFACD",
        ["lightblue"] = "ADD8E6",
        ["lightcoral"] = "F08080",
        ["lightcyan"] = "E0FFFF",
        ["lightgoldenrodyellow"] = "FAFAD2",
        ["lightgray"] = "D3D3D3",
        ["lightgreen"] = "90EE90",
        ["lightgrey"] = "D3D3D3",
        ["lightpink"] = "FFB6C1",
        ["lightsalmon"] = "FFA07A",
        ["lightseagreen"] = "20B2AA",
        ["lightskyblue"] = "87CEFA",
        ["lightslategray"] = "778899",
        ["lightslategrey"] = "778899",
        ["lightsteelblue"] = "B0C4DE",
        ["lightyellow"] = "FFFFE0",
        ["lime"] = "00FF00",
        ["limegreen"] = "32CD32",
        ["linen"] = "FAF0E6",
        ["magenta"] = "FF00FF",
        ["maroon"] = "800000",
        ["mediumaquamarine"] = "66CDAA",
        ["mediumblue"] = "0000CD",
        ["mediumorchid"] = "BA55D3",
        ["mediumpurple"] = "9370DB",
        ["mediumseagreen"] = "3CB371",
        ["mediumslateblue"] = "7B68EE",
        ["mediumspringgreen"] = "00FA9A",
        ["mediumturquoise"] = "48D1CC",
        ["mediumvioletred"] = "C71585",
        ["midnightblue"] = "191970",
        ["mintcream"] = "F5FFFA",
        ["mistyrose"] = "FFE4E1",
        ["moccasin"] = "FFE4B5",
        ["navajowhite"] = "FFDEAD",
        ["navy"] = "000080",
        ["oldlace"] = "FDF5E6",
        ["olive"] = "808000",
        ["olivedrab"] = "6B8E23",
        ["orange"] = "FFA500",
        ["orangered"] = "FF4500",
        ["orchid"] = "DA70D6",
        ["palegoldenrod"] = "EEE8AA",
        ["palegreen"] = "98FB98",
        ["paleturquoise"] = "AFEEEE",
        ["palevioletred"] = "DB7093",
        ["papayawhip"] = "FFEFD5",
        ["peachpuff"] = "FFDAB9",
        ["peru"] = "CD853F",
        ["pink"] = "FFC0CB",
        ["plum"] = "DDA0DD",
        ["powderblue"] = "B0E0E6",
        ["purple"] = "800080",
        ["rebeccapurple"] = "663399",
        ["red"] = "FF0000",
        ["rosybrown"] = "BC8F8F",
        ["royalblue"] = "4169E1",
        ["saddlebrown"] = "8B4513",
        ["salmon"] = "FA8072",
        ["sandybrown"] = "F4A460",
        ["seagreen"] = "2E8B57",
        ["seashell"] = "FFF5EE",
        ["sienna"] = "A0522D",
        ["silver"] = "C0C0C0",
        ["skyblue"] = "87CEEB",
        ["slateblue"] = "6A5ACD",
        ["slategray"] = "708090",
        ["slategrey"] = "708090",
        ["snow"] = "FFFAFA",
        ["springgreen"] = "00FF7F",
        ["steelblue"] = "4682B4",
        ["tan"] = "D2B48C",
        ["teal"] = "008080",
        ["thistle"] = "D8BFD8",
        ["tomato"] = "FF6347",
        ["turquoise"] = "40E0D0",
        ["violet"] = "EE82EE",
        ["wheat"] = "F5DEB3",
        ["white"] = "FFFFFF",
        ["whitesmoke"] = "F5F5F5",
        ["yellow"] = "FFFF00",
        ["yellowgreen"] = "9ACD32"
    };

    static readonly System.Buffers.SearchValues<char> hexDigits = System.Buffers.SearchValues.Create("0123456789abcdefABCDEF");

    static readonly Dictionary<string, string>.AlternateLookup<CharSpan> namedColorsBySpan =
        namedColors.GetAlternateLookup<CharSpan>();

    public static string? NormalizeColor(CharSpan color)
    {
        color = color.Trim();
        if (color.IsEmpty)
        {
            return null;
        }

        if (namedColorsBySpan.TryGetValue(color, out var hex))
        {
            return hex;
        }

        if (color.StartsWith('#'))
        {
            var digits = color[1..];
            if (digits.Length is not (3 or 6) ||
                digits.ContainsAnyExcept(hexDigits))
            {
                return null;
            }

            Span<char> upper = stackalloc char[6];
            for (var i = 0; i < upper.Length; i++)
            {
                upper[i] = char.ToUpperInvariant(digits[digits.Length == 3 ? i / 2 : i]);
            }

            return new(upper);
        }

        // rgb(r, g, b)
        if (color.StartsWith("rgb(", StringComparison.OrdinalIgnoreCase) &&
            color.EndsWith(')'))
        {
            var inner = color[4..^1];
            Span<Range> ranges = stackalloc Range[4];
            if (inner.Split(ranges, ',') == 3 &&
                int.TryParse(inner[ranges[0]].Trim(), out var r) &&
                int.TryParse(inner[ranges[1]].Trim(), out var g) &&
                int.TryParse(inner[ranges[2]].Trim(), out var b))
            {
                return $"{Math.Clamp(r, 0, 255):X2}{Math.Clamp(g, 0, 255):X2}{Math.Clamp(b, 0, 255):X2}";
            }
        }

        return null;
    }

    static (byte[]? Data, string? ContentType) ParseDataUri(string src)
    {
        if (string.IsNullOrEmpty(src) ||
            !src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            return (null, null);
        }

        var commaIndex = src.IndexOf(',');
        if (commaIndex < 0)
        {
            return (null, null);
        }

        var meta = src[5..commaIndex];
        string? contentType;
        var semiIndex = meta.IndexOf(';');
        if (semiIndex >= 0)
        {
            contentType = meta[..semiIndex];
        }
        else
        {
            contentType = meta;
        }

        try
        {
            var data = Convert.FromBase64String(src[(commaIndex + 1)..]);
            return (data, contentType);
        }
        catch
        {
            return (null, null);
        }
    }

    // An <img>'s size in points: its width and height attributes, and where it declares one of
    // them the other follows the picture's own proportions, as in a browser and in Word; where it
    // declares neither, the picture's own pixels. The missing side stood at 100px, which drew
    // html_images' width="150" picture of a 100x75 image 150x100 rather than 150x112.5, its
    // block 14pt taller than Word's.
    static (double Width, double Height) ImageSize(IElement element, byte[] data)
    {
        var width = ParseDimensionAttribute(element, "width");
        var height = ParseDimensionAttribute(element, "height");
        if (width is { } declaredWidth &&
            height is { } declaredHeight)
        {
            return (declaredWidth, declaredHeight);
        }

        if (!ImageHeader.TryRead(data, out var pixelWidth, out var pixelHeight, out _, out _) ||
            pixelWidth <= 0 ||
            pixelHeight <= 0)
        {
            return (width ?? 100, height ?? 100);
        }

        if (width is { } onlyWidth)
        {
            return (onlyWidth, onlyWidth * pixelHeight / pixelWidth);
        }

        if (height is { } onlyHeight)
        {
            return (onlyHeight * pixelWidth / pixelHeight, onlyHeight);
        }

        return (pixelWidth * 0.75, pixelHeight * 0.75);
    }

    static double? ParseDimensionAttribute(IElement element, string attribute)
    {
        var value = element.GetAttribute(attribute);
        if (!string.IsNullOrEmpty(value) &&
            TryParseAttributePixels(value, out var result))
        {
            // HTML <img> width/height are CSS pixels; convert to points (1px = 0.75pt) so the
            // image renders at Word's size. Treating px as pt drew every image ~33% oversized,
            // which also pushed later content down and across page breaks.
            return result * 0.75;
        }

        return null;
    }

    // A size attribute's number of pixels, with a unit after it or none.
    static bool TryParseAttributePixels(CharSpan value, out double result)
    {
        var span = value.Trim();
        if (span.EndsWith("px", StringComparison.OrdinalIgnoreCase) ||
            span.EndsWith("pt", StringComparison.OrdinalIgnoreCase))
        {
            span = span[..^2].TrimEnd();
        }

        return double.TryParse(span, out result);
    }

    static CellVerticalAlignment? VerticalAlignmentOf(string? value)
    {
        var trimmed = value.AsSpan().Trim();
        if (trimmed.IsEmpty)
        {
            return null;
        }

        if (trimmed.Equals("middle", StringComparison.OrdinalIgnoreCase) ||
            trimmed.Equals("center", StringComparison.OrdinalIgnoreCase))
        {
            return CellVerticalAlignment.Center;
        }

        if (trimmed.Equals("bottom", StringComparison.OrdinalIgnoreCase))
        {
            return CellVerticalAlignment.Bottom;
        }

        return CellVerticalAlignment.Top;
    }

    static double? AttributeHeight(IElement element)
    {
        if (element.GetAttribute("height") is { } attribute &&
            double.TryParse(attribute.AsSpan().Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var pixels) &&
            pixels > 0)
        {
            return pixels * tableAttributePixelsToPoints;
        }

        return null;
    }

    static double? CssHeight(HtmlStyle style)
    {
        if (HtmlLength.TryParse(style[HtmlProperty.Height], out var points) &&
            points > 0)
        {
            return points;
        }

        return null;
    }

    static double? Taller(double? first, double? second)
    {
        if (first is { } one && second is { } two)
        {
            return Math.Max(one, two);
        }

        return first ?? second;
    }
}
