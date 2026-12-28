/// <summary>
/// A run of text with consistent formatting. Can also represent an inline image.
/// </summary>
sealed class Run
{
    public required string Text { get; init; }

    // Made when first read, not by an initializer: the parse gives nearly every run its properties, so
    // an initializer made a record per run only for it to be replaced, 4.6 million on large.docx. A run
    // given none still has a record of its own, as the layout tells runs' formatting apart by record.
    RunProperties? properties;

    public RunProperties Properties
    {
        get => LazyInitializer.EnsureInitialized(ref properties, static () => new());
        init => properties = value;
    }

    // What only some runs have, a picture's, a symbol's, a note reference's, a field's and the like, is
    // kept apart, made when a run is given any of it, so that a run of text, which has none of it, does
    // not carry room for it all: with these members inline a run took 296 bytes, so a document of 4.6
    // million runs held 1.4 GB of them, and without them it takes 72.
    Rare? rare;

    sealed class Rare
    {
        public byte[]? InlineImageData;
        public double InlineImageWidthPoints;
        public double InlineImageHeightPoints;
        public string? InlineImageContentType;
        public string? InlineImageDescription;
        public byte[]? InlineImageRasterFallbackData;
        public string? InlineImageRasterFallbackContentType;
        public double InlineImageRotationDegrees;
        public bool InlineImageFlipHorizontal;
        public bool InlineImageFlipVertical;
        public ImageCrop? InlineImageCrop;
        public ImageRecolor? InlineImageRecolor;
        public double InlineImageOpacity = 1;
        public ImageOutline? InlineImageOutline;
        public ImageSoftening? InlineImageSoftening;
        public DrawingShadow? InlineImageShadow;
        public bool InlineImageClipToEllipse;
        public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? InlineImageClipSubpaths;
        public IReadOnlyList<ShapeLayer>? InlineImageClipLayers;
        public ImageEffectExtent? InlineImageEffectExtent;
        public bool InlineImageUncut;
        public PositionalTab? PositionalTab;
        public RunSymbol? Symbol;
        public RubyGuide? Ruby;
        public FormControl? FormControl;
        public MathEquation? Math;
        public string? FootnoteReferenceId;
        public string? EndnoteReferenceId;
        public InlineShapeGroup? InlineShapeGroup;
        public ChartModel? InlineChart;
        public MathFraction? InlineFraction;
        public MetafileDrawing? InlineMetafile;
        public PageFieldKind PageField = PageFieldKind.None;
        public string? PageFieldNumberFormat;
        public string? PageFieldBookmark;

        public Rare Copy() => (Rare) MemberwiseClone();
    }

    // Gives the run a rare member: a value it would have anyway, with none of them, makes nothing.
    void Set<T>(T value, T absent, Action<Rare, T> store)
    {
        if (rare == null &&
            EqualityComparer<T>.Default.Equals(value, absent))
        {
            return;
        }

        store(rare ??= new(), value);
    }

    /// <summary>Inline image data (when the run represents an inline image).</summary>
    public byte[]? InlineImageData
    {
        get => rare?.InlineImageData;
        init => Set(value, null, static (_, given) => _.InlineImageData = given);
    }

    /// <summary>Width of inline image in points.</summary>
    public double InlineImageWidthPoints
    {
        get => rare?.InlineImageWidthPoints ?? 0;
        init => Set(value, 0, static (_, given) => _.InlineImageWidthPoints = given);
    }

    /// <summary>Height of inline image in points.</summary>
    public double InlineImageHeightPoints
    {
        get => rare?.InlineImageHeightPoints ?? 0;
        init => Set(value, 0, static (_, given) => _.InlineImageHeightPoints = given);
    }

    /// <summary>Content type of inline image (e.g., "image/png", "image/svg+xml").</summary>
    public string? InlineImageContentType
    {
        get => rare?.InlineImageContentType;
        init => Set(value, null, static (_, given) => _.InlineImageContentType = given);
    }

    /// <summary>Alt text for the inline image, from <c>wp:docPr</c> / <c>pic:cNvPr</c>
    /// (@descr, else @title). Null when the source supplies none.</summary>
    public string? InlineImageDescription
    {
        get => rare?.InlineImageDescription;
        init => Set(value, null, static (_, given) => _.InlineImageDescription = given);
    }

    /// <summary>Raster bytes from the primary <c>a:blip r:embed</c>, retained when
    /// <see cref="InlineImageData"/> holds the SVG variant: what the painters draw when the
    /// SVG reader gives the document up (<see cref="SvgDrawing.For"/>).</summary>
    public byte[]? InlineImageRasterFallbackData
    {
        get => rare?.InlineImageRasterFallbackData;
        init => Set(value, null, static (_, given) => _.InlineImageRasterFallbackData = given);
    }

    /// <summary>Content type for <see cref="InlineImageRasterFallbackData"/>.</summary>
    public string? InlineImageRasterFallbackContentType
    {
        get => rare?.InlineImageRasterFallbackContentType;
        init => Set(value, null, static (_, given) => _.InlineImageRasterFallbackContentType = given);
    }

    /// <summary>Inline image rotation in degrees (clockwise). 0 means no rotation.</summary>
    public double InlineImageRotationDegrees
    {
        get => rare?.InlineImageRotationDegrees ?? 0;
        init => Set(value, 0, static (_, given) => _.InlineImageRotationDegrees = given);
    }

    /// <summary>Horizontal mirror for the inline image (a:xfrm/@flipH).</summary>
    public bool InlineImageFlipHorizontal
    {
        get => rare?.InlineImageFlipHorizontal ?? false;
        init => Set(value, false, static (_, given) => _.InlineImageFlipHorizontal = given);
    }

    /// <summary>Vertical mirror for the inline image (a:xfrm/@flipV).</summary>
    public bool InlineImageFlipVertical
    {
        get => rare?.InlineImageFlipVertical ?? false;
        init => Set(value, false, static (_, given) => _.InlineImageFlipVertical = given);
    }

    /// <summary>Inline image source-rectangle crop (a:srcRect). Null = no crop.</summary>
    public ImageCrop? InlineImageCrop
    {
        get => rare?.InlineImageCrop;
        init => Set(value, null, static (_, given) => _.InlineImageCrop = given);
    }

    /// <summary>What the blip does to the inline image's colours; see <see cref="ImageElement.Recolor"/>.</summary>
    public ImageRecolor? InlineImageRecolor
    {
        get => rare?.InlineImageRecolor;
        init => Set(value, null, static (_, given) => _.InlineImageRecolor = given);
    }

    /// <summary>Constant transparency for the inline image; see <see cref="ImageElement.Opacity"/>.</summary>
    public double InlineImageOpacity
    {
        get => rare?.InlineImageOpacity ?? 1;
        init => Set(value, 1, static (_, given) => _.InlineImageOpacity = given);
    }

    /// <summary>The inline picture's <c>a:ln</c> outline, null when it has none (<see cref="ImageOutline"/>).</summary>
    public ImageOutline? InlineImageOutline
    {
        get => rare?.InlineImageOutline;
        init => Set(value, null, static (_, given) => _.InlineImageOutline = given);
    }

    /// <summary>The inline image's soft edges and blur; see <see cref="FloatingImageElement.Softening"/>.</summary>
    public ImageSoftening? InlineImageSoftening
    {
        get => rare?.InlineImageSoftening;
        init => Set(value, null, static (_, given) => _.InlineImageSoftening = given);
    }

    /// <summary>The shadow the inline image casts, null when it casts none.</summary>
    public DrawingShadow? InlineImageShadow
    {
        get => rare?.InlineImageShadow;
        init => Set(value, null, static (_, given) => _.InlineImageShadow = given);
    }

    /// <summary>The inline picture's ellipse crop; see <see cref="FloatingImageElement.ClipToEllipse"/>.</summary>
    public bool InlineImageClipToEllipse
    {
        get => rare?.InlineImageClipToEllipse ?? false;
        init => Set(value, false, static (_, given) => _.InlineImageClipToEllipse = given);
    }

    /// <summary>The inline picture's custom-geometry crop; see <see cref="FloatingImageElement.ClipSubpaths"/>.</summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? InlineImageClipSubpaths
    {
        get => rare?.InlineImageClipSubpaths;
        init => Set(value, null, static (_, given) => _.InlineImageClipSubpaths = given);
    }

    /// <summary>What the inline picture's crop is made of; see <see cref="FloatingImageElement.ClipLayers"/>.</summary>
    public IReadOnlyList<ShapeLayer>? InlineImageClipLayers
    {
        get => rare?.InlineImageClipLayers;
        init => Set(value, null, static (_, given) => _.InlineImageClipLayers = given);
    }

    /// <summary>The inline picture's <c>wp:effectExtent</c> — the room reserved around the extent (<see cref="ImageEffectExtent"/>); null when none.</summary>
    public ImageEffectExtent? InlineImageEffectExtent
    {
        get => rare?.InlineImageEffectExtent;
        init => Set(value, null, static (_, given) => _.InlineImageEffectExtent = given);
    }

    /// <summary>
    /// Whether the picture is drawn whole in a line of an exact height, and, turned, past its paragraph. Word cuts
    /// a DrawingML picture to both, and one that VML holds to neither (Word 16's PDF, 2026-12-25).
    /// </summary>
    public bool InlineImageUncut
    {
        get => rare?.InlineImageUncut ?? false;
        init => Set(value, false, static (_, given) => _.InlineImageUncut = given);
    }

    /// <summary>
    /// True when this run represents a single w:tab character.
    /// When true, <see cref="Text"/> is "\t" and the renderer snaps the cursor to the next tab stop.
    /// </summary>
    public bool IsTab { get; init; }

    /// <summary>When set, this tab run is an absolute position tab (<c>w:ptab</c>) rather than a
    /// stop-list tab: it jumps to a position derived from the text area instead of snapping to the
    /// paragraph's <c>w:tabs</c>. <see cref="IsTab"/> is true alongside it.</summary>
    public PositionalTab? PositionalTab
    {
        get => rare?.PositionalTab;
        init => Set(value, null, static (_, given) => _.PositionalTab = given);
    }

    /// <summary>When set, this run is a <c>w:sym</c>: one character of a symbol font, which layout draws
    /// from the font when it is available and from a face that has <see cref="Text"/> (its Unicode
    /// equivalent) when it is not.</summary>
    public RunSymbol? Symbol
    {
        get => rare?.Symbol;
        init => Set(value, null, static (_, given) => _.Symbol = given);
    }

    /// <summary>When set, this run is the base text of a <c>w:ruby</c>, and this the phonetic guide
    /// (<c>w:rt</c>) set over it.</summary>
    public RubyGuide? Ruby
    {
        get => rare?.Ruby;
        init => Set(value, null, static (_, given) => _.Ruby = given);
    }

    /// <summary>When set, this run is (part of) the shown value of a form control: a checkbox, drop-down,
    /// combo box or date. Every run of one control holds the same instance.</summary>
    public FormControl? FormControl
    {
        get => rare?.FormControl;
        init => Set(value, null, static (_, given) => _.FormControl = given);
    }

    /// <summary>When set, this run is (part of) the linear text of an equation, whose MathML this is.
    /// Every run of one equation holds the same instance.</summary>
    public MathEquation? Math
    {
        get => rare?.Math;
        init => Set(value, null, static (_, given) => _.Math = given);
    }

    /// <summary>When set, this run is a footnote-reference marker (empty <see cref="Text"/>); the
    /// id keys into <see cref="ParsedDocument.Footnotes"/>. The raster renderers ignore it; the
    /// text exporters emit an inline marker and collect the note into a trailing notes section.</summary>
    public string? FootnoteReferenceId
    {
        get => rare?.FootnoteReferenceId;
        init => Set(value, null, static (_, given) => _.FootnoteReferenceId = given);
    }

    /// <summary>When set, this run is an endnote-reference marker (empty <see cref="Text"/>); the
    /// id keys into <see cref="ParsedDocument.Endnotes"/>.</summary>
    public string? EndnoteReferenceId
    {
        get => rare?.EndnoteReferenceId;
        init => Set(value, null, static (_, given) => _.EndnoteReferenceId = given);
    }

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
    public InlineShapeGroup? InlineShapeGroup
    {
        get => rare?.InlineShapeGroup;
        init => Set(value, null, static (_, given) => _.InlineShapeGroup = given);
    }

    /// <summary>
    /// An inline chart (<c>c:chart</c> in the run's drawing), read as the chart model a sheet's charts use.
    /// The line reserves its box (<see cref="InlineImageWidthPoints"/> by <see cref="InlineImageHeightPoints"/>)
    /// and layout composes the chart into it (<c>ChartComposer</c>).
    /// </summary>
    public ChartModel? InlineChart
    {
        get => rare?.InlineChart;
        init => Set(value, null, static (_, given) => _.InlineChart = given);
    }

    /// <summary>A built-up fraction set inline (<see cref="MathFraction"/>): the run reserves the stacked
    /// fraction's box and its <see cref="Text"/> is empty.</summary>
    public MathFraction? InlineFraction
    {
        get => rare?.InlineFraction;
        init => Set(value, null, static (_, given) => _.InlineFraction = given);
    }

    /// <summary>
    /// The drawing an inline metafile picture (an OLE object's EMF or WMF preview) plays into
    /// (<see cref="MetafileReader"/>). <see cref="InlineImageData"/> still holds the metafile's bytes,
    /// which the text exporters embed; layout composes this into the picture's box instead.
    /// </summary>
    public MetafileDrawing? InlineMetafile
    {
        get => rare?.InlineMetafile;
        init => Set(value, null, static (_, given) => _.InlineMetafile = given);
    }

    /// <summary>
    /// When not <see cref="PageFieldKind.None"/>, this run is the result of a page-numbering
    /// field (PAGE / NUMPAGES / SECTIONPAGES). <see cref="Text"/> holds Word's cached value; the
    /// engine replaces it with the live value per page, and
    /// the text exporters emit the cached text as-is.
    /// </summary>
    public PageFieldKind PageField
    {
        get => rare?.PageField ?? PageFieldKind.None;
        init => Set(value, PageFieldKind.None, static (_, given) => _.PageField = given);
    }

    /// <summary>The field's <c>\*</c> numeric-format switch (e.g. <c>roman</c>, <c>ALPHABETIC</c>)
    /// when present; null renders the page number as decimal.</summary>
    public string? PageFieldNumberFormat
    {
        get => rare?.PageFieldNumberFormat;
        init => Set(value, null, static (_, given) => _.PageFieldNumberFormat = given);
    }

    /// <summary>The bookmark a <see cref="PageFieldKind.PageReference"/> field names.</summary>
    public string? PageFieldBookmark
    {
        get => rare?.PageFieldBookmark;
        init => Set(value, null, static (_, given) => _.PageFieldBookmark = given);
    }

    /// <summary>
    /// The position in the main document part this run's text was read from, when the parser was asked
    /// to record it; null otherwise, and for a run the parser synthesised (a line break, a field result,
    /// a checkbox glyph). Layout never reads it.
    /// </summary>
    public RunSource? Source { get; init; }

    public Run()
    {
    }

    // Every member of source, which each With method then changes one of. The rare members are copied,
    // not shared, as the With method's own may change them.
    [SetsRequiredMembers]
    Run(Run source)
    {
        Text = source.Text;
        Properties = source.Properties;
        IsTab = source.IsTab;
        HyperlinkUrl = source.HyperlinkUrl;
        Source = source.Source;
        rare = source.rare?.Copy();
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

    /// <summary>The text boxes that stand in the line as this run.</summary>
    public IEnumerable<FloatingTextBoxElement> TextBoxes =>
        InlineShapeGroup?.TextBoxes ?? [];

    /// <summary>A copy of this run with each of its text boxes put through <paramref name="map"/>.</summary>
    public Run WithTextBoxes(Func<FloatingTextBoxElement, FloatingTextBoxElement> map) =>
        new(this)
        {
            InlineShapeGroup = InlineShapeGroup?.WithTextBoxes(map)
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
