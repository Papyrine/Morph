/// <summary>
/// A run of text with consistent formatting. Can also represent an inline image.
/// </summary>
sealed class Run
{
    public required string Text { get; init; }
    public RunProperties Properties { get; init; } = new();

    /// <summary>Inline image data (when the run represents an inline image).</summary>
    public byte[]? InlineImageData { get; init; }

    /// <summary>Width of inline image in points.</summary>
    public double InlineImageWidthPoints { get; init; }

    /// <summary>Height of inline image in points.</summary>
    public double InlineImageHeightPoints { get; init; }

    /// <summary>Content type of inline image (e.g., "image/png", "image/svg+xml").</summary>
    public string? InlineImageContentType { get; init; }

    /// <summary>Alt text for the inline image, from <c>wp:docPr</c> / <c>pic:cNvPr</c>
    /// (@descr, else @title). Null when the source supplies none.</summary>
    public string? InlineImageDescription { get; init; }

    /// <summary>Raster bytes from the primary <c>a:blip r:embed</c>, retained when
    /// <see cref="InlineImageData"/> holds the SVG variant: what the painters draw when the
    /// SVG reader gives the document up (<see cref="SvgDrawing.For"/>).</summary>
    public byte[]? InlineImageRasterFallbackData { get; init; }

    /// <summary>Content type for <see cref="InlineImageRasterFallbackData"/>.</summary>
    public string? InlineImageRasterFallbackContentType { get; init; }

    /// <summary>Inline image rotation in degrees (clockwise). 0 means no rotation.</summary>
    public double InlineImageRotationDegrees { get; init; }

    /// <summary>Horizontal mirror for the inline image (a:xfrm/@flipH).</summary>
    public bool InlineImageFlipHorizontal { get; init; }

    /// <summary>Vertical mirror for the inline image (a:xfrm/@flipV).</summary>
    public bool InlineImageFlipVertical { get; init; }

    /// <summary>Inline image source-rectangle crop (a:srcRect). Null = no crop.</summary>
    public ImageCrop? InlineImageCrop { get; init; }

    /// <summary>Colour-transform effect for the inline image (a:duotone / a:grayscl / a:lum).</summary>
    public BlipColorEffect InlineImageColorEffect { get; init; } = BlipColorEffect.None;

    /// <summary>Duotone dark end for the inline image; see <see cref="ImageElement.DuotoneColorHex"/>.</summary>
    public string? InlineImageDuotoneColorHex { get; init; }

    /// <summary>Duotone light end for the inline image; see <see cref="ImageElement.DuotoneLightColorHex"/>.</summary>
    public string? InlineImageDuotoneLightColorHex { get; init; }

    /// <summary>Constant transparency for the inline image; see <see cref="ImageElement.Opacity"/>.</summary>
    public double InlineImageOpacity { get; init; } = 1;

    /// <summary>The inline picture's <c>a:ln</c> outline, null when it has none (<see cref="ImageOutline"/>).</summary>
    public ImageOutline? InlineImageOutline { get; init; }

    /// <summary>The inline picture's ellipse crop; see <see cref="FloatingImageElement.ClipToEllipse"/>.</summary>
    public bool InlineImageClipToEllipse { get; init; }

    /// <summary>The inline picture's custom-geometry crop; see <see cref="FloatingImageElement.ClipSubpaths"/>.</summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? InlineImageClipSubpaths { get; init; }

    /// <summary>The inline picture's <c>wp:effectExtent</c> — the room reserved around the extent (<see cref="ImageEffectExtent"/>); null when none.</summary>
    public ImageEffectExtent? InlineImageEffectExtent { get; init; }

    /// <summary>
    /// True when this run represents a single w:tab character.
    /// When true, <see cref="Text"/> is "\t" and the renderer snaps the cursor to the next tab stop.
    /// </summary>
    public bool IsTab { get; init; }

    /// <summary>When set, this tab run is an absolute position tab (<c>w:ptab</c>) rather than a
    /// stop-list tab: it jumps to a position derived from the text area instead of snapping to the
    /// paragraph's <c>w:tabs</c>. <see cref="IsTab"/> is true alongside it.</summary>
    public PositionalTab? PositionalTab { get; init; }

    /// <summary>When set, this run is a <c>w:sym</c>: one character of a symbol font, which layout draws
    /// from the font when it is available and from a face that has <see cref="Text"/> (its Unicode
    /// equivalent) when it is not.</summary>
    public RunSymbol? Symbol { get; init; }

    /// <summary>When set, this run is the base text of a <c>w:ruby</c> (a phonetic guide), and this is
    /// the guide's own text (<c>w:rt</c>), set above it. Layout draws the base text only; the HTML
    /// exporter writes <c>&lt;ruby&gt;</c>.</summary>
    public string? RubyText { get; init; }

    /// <summary>When set, this run is (part of) the shown value of a form control: a checkbox, drop-down,
    /// combo box or date. Every run of one control holds the same instance.</summary>
    public FormControl? FormControl { get; init; }

    /// <summary>When set, this run is (part of) the linear text of an equation, whose MathML this is.
    /// Every run of one equation holds the same instance.</summary>
    public MathEquation? Math { get; init; }

    /// <summary>When set, this run is a footnote-reference marker (empty <see cref="Text"/>); the
    /// id keys into <see cref="ParsedDocument.Footnotes"/>. The raster renderers ignore it; the
    /// text exporters emit an inline marker and collect the note into a trailing notes section.</summary>
    public string? FootnoteReferenceId { get; init; }

    /// <summary>When set, this run is an endnote-reference marker (empty <see cref="Text"/>); the
    /// id keys into <see cref="ParsedDocument.Endnotes"/>.</summary>
    public string? EndnoteReferenceId { get; init; }

    /// <summary>
    /// Target of the <c>w:hyperlink</c> that wraps this run (external URI or <c>#anchor</c> for
    /// internal bookmarks). Null when the run is not part of a hyperlink. The raster renderers
    /// ignore this; the HTML/Markdown exporters use it to emit links.
    /// </summary>
    public string? HyperlinkUrl { get; init; }

    /// <summary>
    /// Inline shape group (<c>wpg:wgp</c>) attached to this run, when the run hosts a primitive
    /// drawing made of connector lines / rectangles instead of a picture. Mutually exclusive
    /// with <see cref="InlineImageData"/>.
    /// </summary>
    public InlineShapeGroup? InlineShapeGroup { get; init; }

    /// <summary>
    /// An inline chart (<c>c:chart</c> in the run's drawing), read as the chart model a sheet's charts use.
    /// The line reserves its box (<see cref="InlineImageWidthPoints"/> by <see cref="InlineImageHeightPoints"/>)
    /// and layout composes the chart into it (<c>ChartComposer</c>). A pie or doughnut also keeps its slices
    /// as <see cref="InlineShapeGroup"/>, which the HTML exporter draws.
    /// </summary>
    public ChartModel? InlineChart { get; init; }

    /// <summary>A built-up fraction set inline (<see cref="MathFraction"/>): the run reserves the stacked
    /// fraction's box and its <see cref="Text"/> is empty.</summary>
    public MathFraction? InlineFraction { get; init; }

    /// <summary>
    /// The drawing an inline metafile picture (an OLE object's EMF or WMF preview) plays into
    /// (<see cref="MetafileReader"/>). <see cref="InlineImageData"/> still holds the metafile's bytes,
    /// which the text exporters embed; layout composes this into the picture's box instead.
    /// </summary>
    public MetafileDrawing? InlineMetafile { get; init; }

    /// <summary>
    /// When not <see cref="PageFieldKind.None"/>, this run is the result of a page-numbering
    /// field (PAGE / NUMPAGES / SECTIONPAGES). <see cref="Text"/> holds Word's cached value; the
    /// engine replaces it with the live value per page, and
    /// the text exporters emit the cached text as-is.
    /// </summary>
    public PageFieldKind PageField { get; init; } = PageFieldKind.None;

    /// <summary>The field's <c>\*</c> numeric-format switch (e.g. <c>roman</c>, <c>ALPHABETIC</c>)
    /// when present; null renders the page number as decimal.</summary>
    public string? PageFieldNumberFormat { get; init; }

    /// <summary>The bookmark a <see cref="PageFieldKind.PageReference"/> field names.</summary>
    public string? PageFieldBookmark { get; init; }

    /// <summary>
    /// The position in the main document part this run's text was read from, when the parser was asked
    /// to record it; null otherwise, and for a run the parser synthesised (a line break, a field result,
    /// a checkbox glyph). Layout never reads it.
    /// </summary>
    public RunSource? Source { get; init; }

    public Run()
    {
    }

    // Every member of source, which each With method then changes one of.
    [SetsRequiredMembers]
    Run(Run source)
    {
        Text = source.Text;
        Properties = source.Properties;
        InlineImageData = source.InlineImageData;
        InlineImageWidthPoints = source.InlineImageWidthPoints;
        InlineImageHeightPoints = source.InlineImageHeightPoints;
        InlineImageContentType = source.InlineImageContentType;
        InlineImageDescription = source.InlineImageDescription;
        InlineImageRasterFallbackData = source.InlineImageRasterFallbackData;
        InlineImageRasterFallbackContentType = source.InlineImageRasterFallbackContentType;
        InlineImageRotationDegrees = source.InlineImageRotationDegrees;
        InlineImageFlipHorizontal = source.InlineImageFlipHorizontal;
        InlineImageFlipVertical = source.InlineImageFlipVertical;
        InlineImageCrop = source.InlineImageCrop;
        InlineImageColorEffect = source.InlineImageColorEffect;
        InlineImageDuotoneColorHex = source.InlineImageDuotoneColorHex;
        InlineImageDuotoneLightColorHex = source.InlineImageDuotoneLightColorHex;
        InlineImageOpacity = source.InlineImageOpacity;
        InlineImageOutline = source.InlineImageOutline;
        InlineImageEffectExtent = source.InlineImageEffectExtent;
        InlineImageClipToEllipse = source.InlineImageClipToEllipse;
        InlineImageClipSubpaths = source.InlineImageClipSubpaths;
        IsTab = source.IsTab;
        PositionalTab = source.PositionalTab;
        Symbol = source.Symbol;
        RubyText = source.RubyText;
        FormControl = source.FormControl;
        Math = source.Math;
        FootnoteReferenceId = source.FootnoteReferenceId;
        EndnoteReferenceId = source.EndnoteReferenceId;
        HyperlinkUrl = source.HyperlinkUrl;
        InlineShapeGroup = source.InlineShapeGroup;
        InlineChart = source.InlineChart;
        InlineFraction = source.InlineFraction;
        InlineMetafile = source.InlineMetafile;
        PageField = source.PageField;
        PageFieldNumberFormat = source.PageFieldNumberFormat;
        PageFieldBookmark = source.PageFieldBookmark;
        Source = source.Source;
    }

    /// <summary>
    /// Returns a copy of this run with <see cref="Properties"/> replaced and every other member —
    /// including the page-field marker and note/hyperlink linkage — preserved. Used by the
    /// table-style conditional-formatting cascade, which must not strip a run's identity.
    /// </summary>
    public Run WithProperties(RunProperties properties) =>
        new(this)
        {
            Properties = properties
        };

    /// <summary>
    /// Returns a copy of this run with <see cref="Text"/> replaced and the page-field marker
    /// cleared (the text is now the resolved literal value). Used by the renderers to substitute
    /// a live page number in place of a <see cref="PageField"/> run's cached text.
    /// </summary>
    public Run WithText(string text) =>
        new(this)
        {
            Text = text,
            PageField = PageFieldKind.None,
            PageFieldNumberFormat = null,
            PageFieldBookmark = null
        };

    /// <summary>A copy of this run linked to <paramref name="url"/>, as a picture inside a <c>w:hyperlink</c> is.</summary>
    public Run WithHyperlink(string? url) =>
        new(this)
        {
            HyperlinkUrl = url
        };

    /// <summary>A copy of this run as part of <paramref name="equation"/>.</summary>
    public Run WithMath(MathEquation equation) =>
        new(this)
        {
            Math = equation
        };

    /// <summary>A copy of this run showing the value of <paramref name="formControl"/>.</summary>
    public Run WithFormControl(FormControl formControl) =>
        new(this)
        {
            FormControl = formControl
        };
}
