/// <summary>
/// Paragraph-level properties.
/// </summary>
sealed record ParagraphProperties
{
    public TextAlignment Alignment { get; init; } = TextAlignment.Left;

    /// <summary><c>w:textAlignment</c>: where the line's smaller runs sit against its largest.</summary>
    public FontAlignment FontAlignment { get; init; }

    public double SpacingBeforePoints { get; init; }

    /// <summary>
    /// Whether the paragraph's space-before is ADDED to the previous paragraph's space-after rather
    /// than collapsed with it (<see cref="ParagraphGap"/>): Word's way under
    /// <c>w:doNotUseHTMLParagraphAutoSpacing</c>. ole_chart_preview (compatibility mode 11, written by
    /// LibreOffice) opens Heading 1 11.25pt further down than the larger of an empty paragraph's
    /// 11.25pt after and its own 12pt before puts it, and its second page starts a line further on.
    /// </summary>
    public bool AddsSpacingBefore { get; init; }

    // OpenXML default when not specified
    public double SpacingAfterPoints { get; init; }

    /// <summary>
    /// Whether the space before is Word's "Auto" (<c>w:spacing/@w:beforeAutospacing</c>). The
    /// declared amount is then not used: <see cref="SpacingBeforePoints"/> already holds what Auto
    /// came to for this paragraph where it stands (see <c>DocumentParser.ResolveAutoSpacing</c>). The
    /// flag is kept so a style hands it down to the paragraphs and styles based on it.
    /// </summary>
    internal bool SpacingBeforeAuto { get; init; }

    /// <inheritdoc cref="SpacingBeforeAuto"/>
    internal bool SpacingAfterAuto { get; init; }

    /// <summary>
    /// Line spacing multiplier for Auto mode (1.0 = single, 1.5 = 1.5 lines, 2.0 = double).
    /// Only used when LineSpacingRule is Auto.
    /// </summary>
    public double LineSpacingMultiplier { get; init; } = 1.08;

    /// <summary>
    /// Fixed line spacing in points for Exactly/AtLeast modes.
    /// Only used when LineSpacingRule is Exactly or AtLeast.
    /// </summary>
    public double LineSpacingPoints { get; init; }

    /// <summary>
    /// The line spacing rule to apply.
    /// </summary>
    public LineSpacingRule LineSpacingRule { get; init; } = LineSpacingRule.Auto;

    /// <summary>
    /// <c>w:snapToGrid</c> as the paragraph and its styles resolve it: whether its lines snap to the
    /// document grid. On unless switched off.
    /// </summary>
    public bool SnapToGrid { get; init; } = true;

    /// <summary>
    /// The document grid's line pitch this paragraph's lines snap to (<c>w:docGrid</c>), 0 when they do
    /// not: off a grid, <see cref="SnapToGrid"/> off, in a header, footer or note, or in a table cell
    /// without <c>w:adjustLineHeightInTable</c>. See <see cref="CanonicalTextMeasurer.GridLine"/>.
    /// </summary>
    public double GridLinePitchPoints { get; init; }

    /// <summary>
    /// What the paragraph switches off of the line rules for East Asian text (<c>w:kinsoku</c>,
    /// <c>w:wordWrap</c>, <c>w:autoSpaceDE</c>, <c>w:autoSpaceDN</c>).
    /// </summary>
    public EastAsianLayout EastAsianLayout { get; init; }

    public double FirstLineIndentPoints { get; init; }
    public double LeftIndentPoints { get; init; }
    public double RightIndentPoints { get; init; }

    /// <summary>
    /// Hanging indent in points. When positive, the first line is at LeftIndent
    /// and subsequent lines are further indented by this amount.
    /// OpenXML: w:ind/@w:hanging
    /// </summary>
    public double HangingIndentPoints { get; init; }

    /// <summary>
    /// When true, this paragraph drops its own spacing-before against a preceding paragraph of the
    /// same style and its own spacing-after against a following one (see <see cref="ParagraphGap"/>).
    /// </summary>
    public bool ContextualSpacing { get; init; }

    /// <summary>
    /// When true, line numbers are suppressed for this paragraph.
    /// </summary>
    public bool SuppressLineNumbers { get; init; }

    /// <summary>
    /// When true, automatic hyphenation is suppressed for this paragraph.
    /// </summary>
    public bool SuppressAutoHyphens { get; init; }

    /// <summary>
    /// The document's automatic hyphenation rule when it reaches this paragraph (<c>w:autoHyphenation</c>
    /// on and no <c>w:suppressAutoHyphens</c>); null when the paragraph is not hyphenated.
    /// </summary>
    internal HyphenationSettings? AutoHyphenation { get; init; }

    /// <summary>
    /// Numbering/bullet information for this paragraph. Null if not a list item.
    /// </summary>
    public NumberingInfo? Numbering { get; init; }

    /// <summary>
    /// When true, all lines of this paragraph must be kept on the same page.
    /// If the paragraph doesn't fit, move the entire paragraph to the next page.
    /// </summary>
    public bool KeepLines { get; init; }

    /// <summary>
    /// When true, this paragraph must be kept on the same page as the next paragraph.
    /// Prevents page breaks between this paragraph and the following one.
    /// </summary>
    public bool KeepNext { get; init; }

    /// <summary>
    /// The paragraph's outline level (<c>w:outlineLvl</c>), from its own properties or its style's:
    /// 0 is a top-level heading, 8 the lowest, and 9 (or null) body text.
    /// </summary>
    public int? OutlineLevel { get; init; }

    /// <summary>
    /// When true, prevents widow/orphan lines at page breaks.
    /// A widow is the last line of a paragraph appearing alone at the top of a page.
    /// An orphan is the first line of a paragraph appearing alone at the bottom of a page.
    /// </summary>
    // Default is true per OpenXML spec
    public bool WidowControl { get; init; } = true;

    /// <summary>
    /// When true, forces a page break before this paragraph.
    /// </summary>
    public bool PageBreakBefore { get; init; }

    /// <summary>
    /// Font size in points for the paragraph mark (used for empty paragraphs).
    /// Null means use the default 12pt.
    /// </summary>
    public double? ParagraphMarkFontSizePoints { get; init; }

    /// <summary>
    /// Font family for the paragraph mark, resolved the way its size is — an explicit
    /// <c>w:rFonts/@w:ascii</c> on the mark wins, else the paragraph style chain's face. Null when
    /// neither says anything, leaving the renderer's default. Only consulted where the mark's full
    /// run properties are unavailable (see <c>ParagraphMarkRunProperties</c>), which is where the
    /// line height would otherwise be measured against the wrong face.
    /// </summary>
    public string? ParagraphMarkFontFamily { get; init; }

    /// <summary>
    /// The paragraph mark's w14:shadow, resolved as its size and face are, for the same fallback: a
    /// shadowed mark's line takes its shadow's room (menus/09's empty Title paragraphs).
    /// </summary>
    public TextShadow? ParagraphMarkShadow { get; init; }

    /// <summary>
    /// Run formatting of the paragraph mark (w:pPr/w:rPr resolved over the paragraph style
    /// chain, exactly like a run without direct formatting). Word derives an empty paragraph's
    /// line height from the mark. Null for HTML-sourced paragraphs and for paragraphs inside
    /// table cells and headers/footers, where the mark height is entangled with row-height and
    /// content-box rules not yet modelled.
    /// </summary>
    public RunProperties? ParagraphMarkRunProperties { get; init; }

    /// <summary>
    /// Background/shading color for the paragraph (from w:shd element in w:pPr).
    /// </summary>
    public string? BackgroundColorHex { get; init; }

    /// <summary>
    /// The style ID of this paragraph (e.g., "Heading1", "Normal").
    /// Used for contextual spacing which only collapses spacing between paragraphs of the same style.
    /// </summary>
    public string? StyleId { get; init; }

    /// <summary>
    /// The style this paragraph is actually in: <see cref="StyleId"/> when it names one, otherwise the
    /// document's default paragraph style. Two paragraphs are "the same style" for contextual spacing
    /// by this, so an unstyled paragraph and one that names the default style match as they do in Word.
    /// Null when the source has no notion of a default style.
    /// </summary>
    public string? ResolvedStyleId { get; init; }

    /// <summary>
    /// The paragraph is in the document's default paragraph style, by name or by naming none. The
    /// mark that ends a table row is a paragraph of that style as far as contextual spacing goes
    /// (<c>ParagraphGap.DropsCellEndAfter</c>).
    /// </summary>
    internal bool InDefaultStyle { get; init; }

    /// <summary>
    /// The text is a value or a name along a chart's axis, or a name in its legend. In a Word document each
    /// glyph of it is drawn on the pixel nearest to where it was laid out, not where Word's pen comes to
    /// (<c>CanonicalParagraphMeasurer.DrawAtWordPixels</c>).
    /// </summary>
    internal bool IsChartLabel { get; init; }

    /// <summary>
    /// Paragraph borders (from w:pBdr element in w:pPr).
    /// </summary>
    public CellBorders? Borders { get; init; }

    /// <summary>
    /// Space between the top border and the paragraph text, in points.
    /// From w:pBdr/w:top/@w:space.
    /// </summary>
    public double BorderTopSpacePoints { get; init; }

    /// <summary>
    /// Space between the bottom border and the paragraph text, in points.
    /// From w:pBdr/w:bottom/@w:space.
    /// </summary>
    public double BorderBottomSpacePoints { get; init; }

    /// <summary>
    /// Space between the left border and the paragraph text, in points.
    /// From w:pBdr/w:left/@w:space.
    /// </summary>
    public double BorderLeftSpacePoints { get; init; }

    /// <summary>
    /// Space between the right border and the paragraph text, in points.
    /// From w:pBdr/w:right/@w:space.
    /// </summary>
    public double BorderRightSpacePoints { get; init; }

    /// <summary>
    /// Border drawn between consecutive paragraphs that share the same w:pBdr.
    /// From w:pBdr/w:between. When this and the matching neighbor's border match,
    /// the adjacent top/bottom edges collapse into a single between line.
    /// </summary>
    public BorderEdge BorderBetween { get; init; } = BorderEdge.None;

    /// <summary>
    /// Space around the between border, in points. From w:pBdr/w:between/@w:space.
    /// </summary>
    public double BorderBetweenSpacePoints { get; init; }

    /// <summary>
    /// The room a <c>w:between</c> rule takes between two members of a border group: its
    /// <c>w:space</c>, the rule, and the space again — on top of whatever spacing the two paragraphs
    /// keep between them, and after it. Read off Word's page for border_style_variants' group of
    /// three (10pt Calibri, 8pt after, a 1pt between rule with 4pt space): the members' lines stand
    /// 31.2pt apart where the line and its after make 22.1, and each rule lies 11.6pt under the line
    /// above it — the 8pt after, then the 4pt space. Zero when the paragraph draws no between rule.
    /// </summary>
    internal double BorderBetweenReservePoints
    {
        get
        {
            if (BorderStroke.Draws(BorderBetween))
            {
                return 2 * BorderBetweenSpacePoints + BorderStroke.Extent(BorderBetween.Style, BorderBetween.WidthPoints);
            }

            return 0;
        }
    }

    /// <summary>
    /// Returns true if this paragraph and <paramref name="next"/> belong to the same w:pBdr border
    /// group — a run of consecutive paragraphs Word draws ONE box around rather than one box each
    /// (ECMA-376 §17.3.1.24).
    ///
    /// Word-probed seven ways in a single render (see docs/word-features.md, "Paragraph borders"):
    /// three identical paragraphs give one box with no rule between them, while a difference in the
    /// border COLOUR, its w:space, whether an edge is present at all, or the LEFT INDENT each splits
    /// the run into separate abutting boxes. So the test is equality of the whole border set, of all
    /// four spaces, and of both indents — not merely of the edges' visible geometry. w:between plays
    /// no part in whether the run groups; it only rules the internal boundaries once it has.
    ///
    /// The hanging indent counts too, since it moves the box's left edge (see the H-probe recorded in
    /// the same doc): two paragraphs alike but for w:hanging come out as two abutting boxes, the
    /// smaller-hanging one inset.
    /// </summary>
    internal bool SharesBorderGroupWith(ParagraphProperties next) =>
        Borders is {HasAnyBorder: true} &&
        Borders == next.Borders &&
        BorderTopSpacePoints == next.BorderTopSpacePoints &&
        BorderBottomSpacePoints == next.BorderBottomSpacePoints &&
        BorderLeftSpacePoints == next.BorderLeftSpacePoints &&
        BorderRightSpacePoints == next.BorderRightSpacePoints &&
        BorderBetween == next.BorderBetween &&
        BorderBetweenSpacePoints == next.BorderBetweenSpacePoints &&
        LeftIndentPoints == next.LeftIndentPoints &&
        RightIndentPoints == next.RightIndentPoints &&
        HangingIndentPoints == next.HangingIndentPoints;

    /// <summary>
    /// Custom tab stops for this paragraph, sorted ascending by <see cref="TabStop.PositionPoints"/>.
    /// Excludes cleared stops. Inherited tabs from paragraph styles are merged in at parse time.
    /// </summary>
    public IReadOnlyList<TabStop> TabStops { get; init; } = [];

    /// <summary>
    /// True when any custom tab stop on this paragraph has decimal alignment. Hoisted outside
    /// the per-tab layout loop because the LINQ probe (`TabStops.Any(...)`) boxes the enumerator
    /// on every tab; tab-heavy paragraphs (TOCs, indices) hit this hundreds of times.
    /// Method (not property) so Verify snapshot serialization ignores it.
    /// </summary>
    public bool HasDecimalTabStop()
    {
        for (var index = 0; index < TabStops.Count; index++)
        {
            if (TabStops[index].Alignment == TabAlignment.Decimal)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Document-level default tab stop width in points (from w:defaultTabStop in settings.xml).
    /// Used to snap tab characters past the last explicit stop. Default 36 points (0.5 inch).
    /// </summary>
    public double DefaultTabStopPoints { get; init; } = 36;

    /// <summary>
    /// Drop cap position for this paragraph (w:framePr/w:dropCap). Default <see cref="DropCapPosition.None"/>.
    /// </summary>
    public DropCapPosition DropCap { get; init; } = DropCapPosition.None;

    /// <summary>
    /// Number of lines the drop cap spans (w:framePr/w:lines). Only relevant when <see cref="DropCap"/> is not None.
    /// </summary>
    public int DropCapLines { get; init; }

    /// <summary>
    /// The drop cap's distance from the text, in points (w:framePr/w:hSpace, Word's Drop Cap dialog's
    /// "Distance from text"). Only relevant when <see cref="DropCap"/> is not None.
    /// </summary>
    public double DropCapSpacePoints { get; init; }

    /// <summary>
    /// Text-frame positioning (w:framePr with anchors/alignment/offset/size). Null when the
    /// paragraph is not framed, or when the frame is a drop-cap-only frame (see <see cref="DropCap"/>).
    /// Consecutive paragraphs whose frames are value-equal form one floating text frame.
    /// </summary>
    public ParagraphFrame? Frame { get; init; }

    /// <summary>
    /// Whether the paragraph reads right-to-left (w:bidi). Renderer does not yet reverse text order.
    /// </summary>
    public bool IsRightToLeft { get; init; }

    /// <summary>
    /// <c>w:mirrorIndents</c> — when true, the paragraph's left and right indents swap on
    /// even-numbered pages (mirror printing for facing pages). Applied at render time
    /// using the current page index parity.
    /// </summary>
    public bool MirrorIndents { get; init; }
}
