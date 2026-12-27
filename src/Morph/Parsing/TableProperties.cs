/// <summary>Reference frame for a floating table's <c>tblpY</c> offset.</summary>
enum FloatingTableVerticalAnchor
{
    /// <summary>Anchored to the surrounding text-flow position (default for unspecified).</summary>
    Text,

    /// <summary>Anchored to the top of the page's content area (margin top).</summary>
    Margin,

    /// <summary>Anchored to the top edge of the page itself.</summary>
    Page
}

/// <summary>Reference frame for a floating table's <c>tblpX</c> offset.</summary>
enum FloatingTableHorizontalAnchor
{
    /// <summary>Anchored to the column / text-flow column (default for unspecified).</summary>
    Text,

    /// <summary>Anchored to the page margin edge.</summary>
    Margin,

    /// <summary>Anchored to the page edge.</summary>
    Page
}

/// <summary>
/// Table-level properties.
/// </summary>
sealed record TableProperties
{
    /// <summary>The table's title for assistive technology (<c>w:tblCaption</c>, Word's Alt Text title).</summary>
    public string? Caption { get; init; }

    /// <summary>The table's description for assistive technology (<c>w:tblDescription</c>).</summary>
    public string? Description { get; init; }

    /// <summary>
    /// Whether the table's look sets its last row apart as a total row (<c>w:tblLook/@w:lastRow</c>).
    /// </summary>
    public bool HasTotalRow { get; init; }

    /// <summary>Whether this table is a floating table with absolute positioning (w:tblpPr).</summary>
    public bool IsFloating { get; init; }

    /// <summary>
    /// Whether this table is a spreadsheet's printed grid (<c>SheetGridBuilder</c>) rather than a Word
    /// table. Excel paginates a sheet by its own rules, which the engine approximates: a fit-to-page grid
    /// is scaled to fill the page, and measuring it a hair over must not spill a row onto a page Excel
    /// never prints, so a grid keeps the shared 2% rounding slack when deciding whether it fits. A Word
    /// table fits strictly — see <c>Fragmenter.TableFitsHere</c>.
    /// </summary>
    public bool IsSheetGrid { get; init; }

    /// <summary>
    /// Whether this table is a slide's (<c>SlideTableParser</c>) rather than a Word table. PowerPoint sets
    /// one by rules of its own, probed in PowerPoint 16 (2026-12-24): a border is centred on its cell's
    /// edge at the width it declares and takes no room, so rows of 40pt stand 40pt apart under lines of
    /// 12pt and of none; and a cell keeps to its own margins whatever the others in its row declare.
    /// </summary>
    public bool IsSlideTable { get; init; }

    /// <summary>
    /// What a slide's table lays behind all its cells, to be seen through those with no fill of their own, as
    /// <see cref="TableCellProperties.Fill"/>.
    /// </summary>
    public FloatingShapeElement? Fill { get; init; }

    /// <summary>
    /// Vertical offset in points from the floating-table anchor (w:tblpPr/@w:tblpY).
    /// Only meaningful when <see cref="IsFloating"/> is true. Morph treats floating tables
    /// inline today, so this is added as a y-offset before the table's first row to
    /// approximate Word's positioning.
    /// </summary>
    public double FloatingYOffsetPoints { get; init; }

    /// <summary>
    /// Horizontal offset in points from the floating-table anchor (w:tblpPr/@w:tblpX).
    /// Only meaningful when <see cref="IsFloating"/> is true and <see cref="FloatingAlignment"/> is not set.
    /// </summary>
    public double FloatingXOffsetPoints { get; init; }

    /// <summary>
    /// Which side of its anchor a floating table stands at (w:tblpPr/@w:tblpXSpec, or its w:jc), in place
    /// of <see cref="FloatingXOffsetPoints"/>. Null when it stands at its offset.
    /// </summary>
    public FloatingTableAlignment? FloatingAlignment { get; init; }

    /// <summary>What <see cref="FloatingYOffsetPoints"/> is measured from (w:tblpPr/@w:vertAnchor).</summary>
    public FloatingTableVerticalAnchor FloatingVerticalAnchor { get; init; } = FloatingTableVerticalAnchor.Text;

    /// <summary>What <see cref="FloatingXOffsetPoints"/> is measured from (w:tblpPr/@w:horzAnchor).</summary>
    public FloatingTableHorizontalAnchor FloatingHorizontalAnchor { get; init; } = FloatingTableHorizontalAnchor.Text;

    /// <summary>
    /// How far text keeps from a floating table on each side, in points (w:tblpPr/@w:topFromText,
    /// rightFromText, bottomFromText, leftFromText). Only meaningful when <see cref="IsFloating"/> is
    /// true; the text of a cell wraps round the table's box out to these (<c>CellFloatWrap</c>).
    /// </summary>
    public CellSpacing FloatingDistance { get; init; } = new();

    /// <summary>Default borders for cells (from w:tblBorders). Null means no borders.</summary>
    public CellBorders? DefaultBorders { get; init; }

    /// <summary>Inside horizontal border (between rows). Null means none.</summary>
    public BorderEdge? InsideHorizontalBorder { get; init; }

    /// <summary>Inside vertical border (between columns). Null means none.</summary>
    public BorderEdge? InsideVerticalBorder { get; init; }

    /// <summary>Default cell padding (used when cell doesn't specify its own).</summary>
    public CellSpacing DefaultCellPadding { get; init; } = new();

    /// <summary>
    /// Whether <see cref="DefaultCellPadding"/> was declared (the table's <c>w:tblCellMar</c> or its
    /// style's) rather than defaulted, so a zero in it is the author's.
    /// </summary>
    public bool DefaultCellPaddingDeclared { get; init; }

    /// <summary>Default cell margins (used when cell doesn't specify its own).</summary>
    public CellSpacing DefaultCellMargin { get; init; } = new();

    /// <summary>
    /// Offset of the table's left BORDER from the left margin (can be negative). Resolved by
    /// <c>TableStyleParser.ResolveTableIndent</c> from <c>w:tblInd</c>: the indent itself in
    /// compatibility mode 15, the indent minus the first cell's left margin in modes 12 and 14, where
    /// <c>w:tblInd</c> positions the text rather than the border.
    /// </summary>
    public double IndentPoints { get; init; }

    /// <summary>What the rules at the table's ends add to where its indent, alignment or offset put it.</summary>
    public TableShifts Shifts { get; init; }

    /// <summary>Column widths from the table grid (w:tblGrid), in points. Null if not specified.</summary>
    public IReadOnlyList<double>? GridColumnWidths { get; init; }

    /// <summary>Explicit table width from <c>w:tblW</c> with <c>w:type="dxa"</c>, in points.
    /// Null when the table omits <c>w:tblW</c> or specifies it as auto/pct (the autofit
    /// path will resolve those forms from the grid / available width instead).</summary>
    public double? PreferredWidthPoints { get; init; }

    /// <summary>True when the table sets <c>w:tblW w:type="pct"</c> with a positive value —
    /// the table is intended to fill its container, even when columns/cells don't carry
    /// explicit widths. Drives the content-based autofit pass to scale natural widths up
    /// to the available width instead of hugging content.</summary>
    public bool FillContainer { get; init; }

    /// <summary>The <c>w:tblW w:type="pct"</c> value as a fraction of the container
    /// (pct units are 50ths of a percent: 5000 = 1.0). The width target is
    /// fraction × available width — labels/15's sheet is 4880 pct (97.6%), whose grid
    /// already sums to exactly that; scaling it to 100% shifted all eight columns.
    /// Null when the width is dxa/auto/missing; consumers fall back to 1.0 when
    /// <see cref="FillContainer"/> is set without a stored fraction (HTML-sourced tables).</summary>
    public double? PreferredWidthFraction { get; init; }

    /// <summary>
    /// How much wider than the text column a table's BORDER box may run, in points: in compatibility
    /// modes 12 and 14 the column bounds the text extent, and the first cell's left margin plus the
    /// last cell's right margin hang outside it (a 100% table is column + both margins wide, an
    /// autofit table may grow to that too); zero in mode 15, where the column bounds the border box.
    /// Resolved by <c>TableStyleParser.ResolveTableWidthOverhang</c> — see <c>TableLayout.CalculateColumnWidths</c>.
    /// </summary>
    public double WidthOverhangPoints { get; init; }

    /// <summary>
    /// Table-level horizontal alignment within the page content area (from w:tblPr/w:jc).
    /// Justify is not valid for tables and is treated as Left.
    /// </summary>
    public TextAlignment Alignment { get; init; } = TextAlignment.Left;

    /// <summary>
    /// Whether the columns run from right to left (<c>w:bidiVisual</c>). The rows keep their cells in reading
    /// order, the first one the rightmost, and what is said of a left side here and on the cells (the indent,
    /// an alignment, a border) is meant for the side the table starts at, the right; only the cells' margins
    /// stay as they are. Word-probed 2026-12-27 (<c>_probe_bidi</c>, <c>_probe_bidimore</c>).
    /// </summary>
    public bool IsRightToLeft { get; init; }

    /// <summary>
    /// Whether the table uses automatic column-width fitting (w:tblLayout/@type="autofit").
    /// Default true matches Word's behaviour for tables without an explicit layout type.
    /// When false, column widths are taken verbatim from <see cref="GridColumnWidths"/>.
    /// </summary>
    public bool IsAutoFit { get; init; } = true;

    /// <summary>
    /// Cell spacing in points (from <c>w:tblCellSpacing</c>). When non-zero, switches the
    /// table to the "detached border" model — each cell renders inside a box shrunk by
    /// <see cref="CellSpacingPoints"/> on every edge, producing visible gaps of
    /// <c>2 * CellSpacingPoints</c> between adjacent cells. Per ECMA-376 §17.4.44 the value
    /// applies as additional padding on each side of every cell, so the visible gap
    /// between two cells is twice this value.
    /// </summary>
    public double CellSpacingPoints { get; init; }

    /// <summary>
    /// The rule each cell's own box draws under the detached model, where it is not the table's
    /// frame: an HTML <c>border</c> table frames itself at the attribute's width and rules every
    /// cell 1 CSS px. Null means the cells carry the frame's edges, as a DOCX table's do. The gap
    /// between two cells is set by this rule, the gap at the table's edge by the frame
    /// (<c>TableLayout.CellSpacingInsets</c>).
    /// </summary>
    public BorderEdge? DetachedCellRule { get; init; }
}
