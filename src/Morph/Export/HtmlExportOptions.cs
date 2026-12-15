namespace Morph;

/// <summary>
/// Options for the HTML exporter.
/// </summary>
public sealed record HtmlExportOptions : ExportOptions
{
    /// <summary>
    /// When true (default), output is indented with two-space steps and each block element sits on
    /// its own line. Disable for compact / minified output.
    /// </summary>
    public bool PrettyFormat { get; init; } = true;

    /// <summary>
    /// When true (default), the output is a complete <c>&lt;!doctype html&gt;</c> document with a
    /// <c>&lt;head&gt;&lt;style&gt;…&lt;/style&gt;&lt;/head&gt;</c> block of Word-like default
    /// styles, so the file renders in a browser without any external CSS. When false the exporter
    /// emits just the body-level fragment — useful for embedding into a larger page where the
    /// surrounding stylesheet already supplies typography defaults.
    /// </summary>
    public bool EmitDocument { get; init; } = true;

    /// <summary>
    /// When true (default) and <see cref="EmitDocument"/> is on, the head carries the document's
    /// core properties as <c>&lt;meta&gt;</c> tags: author, description, keywords and subject. Turn
    /// it off to publish a page without the author's name.
    /// </summary>
    public bool WriteDocumentProperties { get; init; } = true;

    /// <summary>
    /// When true and <see cref="EmitDocument"/> is on, the head also carries each custom property as
    /// <c>&lt;meta name="word:custom:&lt;name&gt;"&gt;</c>. Off by default: custom properties are mostly
    /// what a workflow left in the file, and a sensitivity label's carry its owner's email address.
    /// </summary>
    public bool WriteCustomProperties { get; init; }

    /// <summary>
    /// When true, a checkbox, drop-down, combo box or date content control, and a legacy checkbox form
    /// field, is written as a disabled form element (<c>&lt;input type="checkbox"&gt;</c>,
    /// <c>&lt;select&gt;</c>, <c>&lt;input&gt;</c> with a <c>&lt;datalist&gt;</c>,
    /// <c>&lt;input type="date"&gt;</c>), which a screen reader announces as the control it is. Off by
    /// default: each is then the text Word prints for it (☒, the chosen item, the date as shown),
    /// which looks like Word's page where a browser's own controls do not.
    /// </summary>
    public bool WriteFormControls { get; init; }

    /// <summary>
    /// When true, a table of contents (its entries' paragraphs, in Word's TOC 1 to TOC 9 styles) is
    /// written afresh from the document's headings, as nested lists of links without page numbers,
    /// rather than as the entries Word last stored. A table of contents not updated since the
    /// headings changed, or never filled in, then lists them as they are; the levels are the TOC
    /// field's <c>\o</c>, else 1 to 3. Either way it is a <c>&lt;nav&gt;</c>.
    /// </summary>
    public bool RegenerateTableOfContents { get; init; }

    /// <summary>
    /// What a page-numbering field writes. Defaults to <see cref="HtmlPageFields.OnePage"/>: the export
    /// reflows into one page.
    /// </summary>
    public HtmlPageFields PageFields { get; init; } = HtmlPageFields.OnePage;

    /// <summary>
    /// When true, each section of a Word document shows its own header and footer: the first
    /// section's header opens the export, a section whose header differs from the one before has it
    /// written where it starts, a section whose footer differs from the one after has it written
    /// where it ends, and the last section's footer closes the export. Each section shows what its
    /// first page does (the first-page variant under "Different first page"). Off by default: one
    /// header and one footer stand for the whole document.
    /// </summary>
    public bool SectionHeadersAndFooters { get; init; }

    /// <summary>
    /// When true (default), the document's header and footer are written: one pair for the whole
    /// document, or each section's under <see cref="SectionHeadersAndFooters"/>. Turn it off to write
    /// the body alone, as for a page that shows its own heading and footing around the export.
    /// </summary>
    public bool WriteHeadersAndFooters { get; init; } = true;

    // Whether each section's header and footer is written where the sections change.
    internal bool WritesSectionHeadersAndFooters => WriteHeadersAndFooters && SectionHeadersAndFooters;

    /// <summary>
    /// When set, only what the layout puts on the pages of this 1-based inclusive range is written:
    /// the pages the PDF and image exports draw, at their default font width scale. The export
    /// reflows, so it cuts between blocks rather than lines: a paragraph with a line on one of the
    /// pages is written whole, a table is cut between its rows (with its header row, as Word repeats
    /// it), and a floating picture or shape goes with the paragraph it is anchored to. A range that
    /// starts in a later section takes that section's page. The document is laid out to find the
    /// pages, as far as the range's last page, so the first pages of a long document are found without
    /// laying out the rest; a field in the body that reads a page number (PAGE, NUMPAGES, PAGEREF) needs the
    /// whole layout, which costs what a PDF export's does. Null (default) writes the whole document.
    /// </summary>
    public PageRange? Pages { get; init; }

    /// <summary>
    /// How text a tracked change inserted or deleted is written. Defaults to
    /// <see cref="HtmlTrackedChanges.Printed"/>, as Word prints the document with its markup shown.
    /// </summary>
    public HtmlTrackedChanges TrackedChanges { get; init; } = HtmlTrackedChanges.Printed;

    /// <summary>
    /// When true (the default), an equation is written as MathML (<c>&lt;math&gt;</c>), which a browser
    /// lays out as mathematics and a screen reader reads as it. Set it false for the linear text Word's
    /// own linear format reads, with only fractions stacked, for a reader with no MathML.
    /// </summary>
    public bool WriteMathMl { get; init; } = true;

    /// <summary>
    /// When true (default), images are inlined as <c>data:</c> URIs so the produced HTML is a
    /// single self-contained file. When false and no <see cref="ImageHandler"/> is supplied, image
    /// references are omitted (the surrounding paragraph is preserved).
    /// </summary>
    public bool EmbedImagesAsBase64 { get; init; } = true;

    /// <summary>
    /// Optional callback that decides how each image is referenced in the output. Receives the
    /// image bytes and metadata; returns the value to place in <c>src=</c> (an absolute URL, a
    /// relative path the caller has written to disk, a data URI of its choosing, etc.). When set
    /// it takes precedence over <see cref="EmbedImagesAsBase64"/>. It is asked once per distinct
    /// picture: one repeated at the same size and type (a logo in every table row) reuses the first
    /// answer, so a handler writing files writes each picture once.
    /// </summary>
    public Func<EmbeddedImage, string>? ImageHandler { get; init; }

    /// <summary>
    /// The largest image, in bytes, the export embeds or hands to <see cref="ImageHandler"/>
    /// (default 32 MiB). A larger one is left out, with a <see cref="WarningKind.LimitExceeded"/>
    /// warning. Null for no limit.
    /// </summary>
    public long? MaxImageBytes { get; init; } = 32L * 1024 * 1024;

    /// <summary>
    /// How deep tables may nest inside one another's cells (default 32). A table nested deeper is
    /// left out, with a <see cref="WarningKind.LimitExceeded"/> warning. Null for no limit.
    /// </summary>
    public int? MaxTableNesting { get; init; } = 32;

    /// <summary>
    /// The most characters the export writes (default 256 million). Once the output passes it, the
    /// blocks after are left out, with a <see cref="WarningKind.LimitExceeded"/> warning: a small
    /// document that repeats a large image can otherwise produce an output many times its size.
    /// Null for no limit.
    /// </summary>
    public long? MaxOutputCharacters { get; init; } = 256L * 1024 * 1024;

    // The export's cancellation, set by the converters from their own cancel parameter and checked
    // before each block, list item and table row is written.
    internal Cancel Cancellation { get; init; }
}
