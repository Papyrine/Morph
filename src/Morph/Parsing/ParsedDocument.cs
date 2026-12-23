/// <summary>
/// Represents a parsed DOCX document.
/// </summary>
sealed class ParsedDocument
{
    public required PageSettings PageSettings { get; init; }
    public required IReadOnlyList<DocumentElement> Elements { get; init; }
    public HeaderFooterContent? Header { get; init; }
    public HeaderFooterContent? Footer { get; init; }
    public HeaderFooterContent? FirstPageHeader { get; init; }
    public HeaderFooterContent? FirstPageFooter { get; init; }

    /// <summary>
    /// Header for even-numbered pages when the document opts in via w:evenAndOddHeaders.
    /// Null when even-page headers aren't enabled — pages 2/4/6 fall back to <see cref="Header"/>.
    /// </summary>
    public HeaderFooterContent? EvenPageHeader { get; init; }

    /// <summary>
    /// Footer for even-numbered pages when the document opts in via w:evenAndOddHeaders.
    /// Null when even-page footers aren't enabled.
    /// </summary>
    public HeaderFooterContent? EvenPageFooter { get; init; }

    /// <summary>
    /// Document-level hyphenation settings.
    /// </summary>
    public HyphenationSettings Hyphenation { get; init; } = new();

    /// <summary>
    /// Theme colors from the document theme.
    /// </summary>
    public ThemeColors? ThemeColors { get; init; }

    /// <summary>
    /// Theme fonts from the document theme.
    /// </summary>
    public ThemeFonts? ThemeFonts { get; init; }

    /// <summary>
    /// Word compatibility settings from the document.
    /// </summary>
    public CompatibilitySettings Compatibility { get; init; } = new();

    /// <summary>
    /// Named bookmarks in the document body (w:bookmarkStart). Bookmarks are invisible —
    /// they exist for cross-reference fields and hyperlink anchors.
    /// </summary>
    public IReadOnlyList<Bookmark> Bookmarks { get; init; } = [];

    /// <summary>
    /// Reviewer comments parsed from word/comments.xml. Comments are not rendered today.
    /// </summary>
    public IReadOnlyList<Comment> Comments { get; init; } = [];

    /// <summary>
    /// Tracked change revisions (w:ins / w:del). Currently captured in the model only —
    /// renderers neither show insertions in revision colour nor strike out deletions.
    /// </summary>
    public IReadOnlyList<TrackedChange> TrackedChanges { get; init; } = [];

    /// <summary>
    /// Document protection / editing-restriction settings (w:documentProtection).
    /// Has no rendering effect — exposed for consumers that care about read-only state.
    /// </summary>
    public DocumentProtectionSettings Protection { get; init; } = new();

    /// <summary>
    /// Field codes (w:fldChar/w:instrText) captured from the document body. Renderers continue
    /// to emit each field's cached result text inline; this list lets consumers see which fields
    /// are present (PAGE, TOC, REF, HYPERLINK, etc.) without re-walking the OOXML.
    /// </summary>
    public IReadOnlyList<FieldCode> FieldCodes { get; init; } = [];

    /// <summary>
    /// True when a <c>NUMPAGES</c> or <c>SECTIONPAGES</c> field appears anywhere (body, header or
    /// footer). Those fields need the final page total, which a single-pass renderer only knows
    /// after laying the document out — the raster/PDF converters run a gated counting pass first
    /// when this is set. <c>PAGE</c> alone does not set it (the current page number is known during
    /// the normal pass).
    /// </summary>
    public bool RequiresTotalPageCount { get; init; }

    /// <summary>
    /// True when every page field's cached text is already correct for the instance that carries
    /// it — a presentation caches each slide's own number in its <c>a:fld</c> — so the reflowing
    /// text exporters keep the cached text instead of evaluating the document as a single page.
    /// </summary>
    public bool PageFieldsPreEvaluated { get; init; }

    /// <summary>
    /// True for a PowerPoint deck: every page is a slide of absolutely-placed text boxes, laid out by
    /// PowerPoint's rules rather than Word's. The HTML exporter sets a slide paragraph's line on its
    /// face's own single line, gives a slide's list items their paragraph spacing, and clips each
    /// slide to its box.
    /// </summary>
    public bool IsSlideDeck { get; init; }

    /// <summary>
    /// Footnotes from word/footnotes.xml. The layout engine stacks a cited note at the bottom of the
    /// page its reference lands on (<see cref="DocumentNotes"/>).
    /// </summary>
    public IReadOnlyList<Footnote> Footnotes { get; init; } = [];

    /// <summary>
    /// Endnotes from word/endnotes.xml. The layout engine flows the cited notes after the body.
    /// </summary>
    public IReadOnlyList<Endnote> Endnotes { get; init; } = [];

    /// <summary>
    /// The separator paragraphs of the notes parts (<c>w:type="separator"</c> /
    /// <c>"continuationSeparator"</c>), runs stripped: Word draws each as its paragraph style's mark
    /// line carrying a rule — the font's strikethrough stroke, 2in long for a separator and the column
    /// width for a continuation — and draws one even when the entry is empty, so the parser
    /// synthesises a single-spaced default paragraph for a part that declares none. A continuation is
    /// drawn on the separator's paragraph, whatever its own says (Fragmenter.SeparatorRow).
    /// </summary>
    public ParagraphElement? FootnoteSeparator { get; init; }

    public ParagraphElement? FootnoteContinuationSeparator { get; init; }

    public ParagraphElement? EndnoteSeparator { get; init; }

    public ParagraphElement? EndnoteContinuationSeparator { get; init; }

    /// <summary>
    /// The endnote counter style (settings.xml <c>w:endnotePr/w:numFmt</c>). Word's default is
    /// lowercase roman — an undeclared endnote mark reads "i", not "1" — where footnotes default
    /// to decimal. Drives the notes appendix numbering so it matches the reference marks.
    /// </summary>
    public ListNumberFormat EndnoteNumberFormat { get; init; } = ListNumberFormat.LowerRoman;

    /// <summary>
    /// settings.xml <c>w:endnotePr/w:pos</c> is <c>sectEnd</c>: each section's cited endnotes stand
    /// at the end of that section, under its last line, rather than all at the document's end.
    /// </summary>
    public bool EndnotesAtSectionEnd { get; init; }

    /// <summary>
    /// Embedded OLE objects (w:object / o:OLEObject) referenced from the document body.
    /// Renderer does not yet draw the embedded payload — these are captured for inspection only.
    /// </summary>
    public IReadOnlyList<EmbeddedObject> EmbeddedObjects { get; init; } = [];

    /// <summary>
    /// Watermarks extracted from the document's header parts. Drawn behind body content on every page.
    /// </summary>
    public IReadOnlyList<Watermark> Watermarks { get; init; } = [];

    /// <summary>
    /// Presence flags for advanced OOXML features that the renderer doesn't yet draw.
    /// Lets consumers decide whether to fall back to Word for the document.
    /// </summary>
    public DocumentFeatures Features { get; init; } = new();

    /// <summary>The document's title, language and other properties.</summary>
    public DocumentMetadata Metadata { get; init; } = new();
}
