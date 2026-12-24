/// <summary>
/// Represents a WordArt text element with special formatting.
/// </summary>
sealed class WordArtElement : DocumentElement,
    IWordArtVisual
{
    /// <summary>The text content of the WordArt.</summary>
    public required string Text { get; init; }

    /// <summary>
    /// The text as the paragraph of runs it was read from, where a page field is among them and its number is
    /// the layout's to give (<c>Fragmenter.Flow.MapPageFields</c>); null for any other text.
    /// </summary>
    public ParagraphElement? FieldParagraph { get; init; }

    /// <summary>Width in points.</summary>
    public required double WidthPoints { get; init; }

    /// <summary>Height in points.</summary>
    public required double HeightPoints { get; init; }

    /// <summary>Font family for the text.</summary>
    public string FontFamily { get; init; } = DefaultFontSettings.DefaultFont;

    /// <summary>Font size in points.</summary>
    public double FontSizePoints { get; init; } = 36;

    /// <summary>Whether the text is bold.</summary>
    public bool Bold { get; init; }

    /// <summary>Whether the text is italic.</summary>
    public bool Italic { get; init; }

    /// <summary>Text fill color (hex). Null for default black.</summary>
    public string? FillColorHex { get; init; }

    /// <summary>Text outline color (hex). Null for no outline.</summary>
    public string? OutlineColorHex { get; init; }

    /// <summary>Text outline width in points.</summary>
    public double OutlineWidthPoints { get; init; }

    /// <summary>
    /// Box border colour (hex) from the shape's <c>a:ln</c>, for UNWARPED shapes only — a
    /// text-carrying wsp without a real text warp is Word's inline text box, and its
    /// <c>a:ln</c> is the box frame, not a glyph stroke (business/06's LOGO box). Warped
    /// WordArt keeps the legacy glyph-outline interpretation.
    /// </summary>
    public string? BoxLineColorHex { get; init; }

    /// <summary>Box border width in points.</summary>
    public double BoxLineWidthPoints { get; init; }

    /// <summary>Box border opacity (0..1).</summary>
    public double BoxLineAlpha { get; init; } = 1;

    /// <summary>
    /// Box BACKGROUND colour (hex) from the shape's own <c>a:solidFill</c>, for UNWARPED shapes
    /// only and on the same reasoning as <see cref="BoxLineColorHex"/>: the fill of Word's inline
    /// text box paints behind the text rather than colouring the glyphs.
    /// </summary>
    public string? BoxFillColorHex { get; init; }

    /// <summary>
    /// Box contours when it is richer than a rectangle, normalized to the unit square exactly like
    /// <see cref="FloatingTextBoxElement.Subpaths"/> and filled even-odd so a ring stays hollow.
    /// brochures/08's "Contoso Logo" is a <c>prstGeom prst="frame"</c> — a white RING, which is why
    /// filling its box as a solid rectangle painted a block Word never draws.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? BoxSubpaths { get; init; }

    /// <summary>What the box is painted in when one outline cannot say it, as <see cref="FloatingShapeElement.Layers"/>.</summary>
    public IReadOnlyList<ShapeLayer>? BoxLayers { get; init; }

    /// <summary>
    /// Whether the box is an ellipse. Carried separately from <see cref="BoxSubpaths"/> because
    /// <c>PresetShapeGeometry</c> has no ellipse builder and the backends draw a true oval.
    /// </summary>
    public bool BoxIsEllipse { get; init; }

    /// <summary>
    /// Alignment of the containing paragraph. <c>ParseWordArt</c> emits the WordArt as a SIBLING of
    /// its paragraph, so without this the paragraph's <c>w:jc</c> is lost and the box always draws
    /// at the content-box left edge — brochures/08's logo frame landed 43px left of Word's.
    /// </summary>
    public TextAlignment Alignment { get; init; } = TextAlignment.Left;

    /// <summary>
    /// The containing paragraph's <c>w:spacing</c> before and after, in points, for the same reason as
    /// <see cref="Alignment"/>: the WordArt is emitted in place of its paragraph, so the paragraph's
    /// spacing has to travel with it. wordart's arch-up paragraph declares 10pt after, and every warp
    /// below it sat that much high until it did. Zero before when text of the same paragraph was
    /// emitted ahead of it and already took that spacing.
    /// </summary>
    public double SpacingBeforePoints { get; init; }

    /// <inheritdoc cref="SpacingBeforePoints"/>
    public double SpacingAfterPoints { get; init; }

    /// <summary>
    /// The paragraph the box stands alone in, when it does: its line is then that paragraph's line
    /// holding nothing but the box, sized as a picture alone on its line is
    /// (<c>CanonicalParagraphMeasurer.BoxLine</c>). Null when text shares the paragraph.
    /// </summary>
    public ParagraphProperties? HostParagraph { get; init; }

    /// <summary>The inline box's <c>wp:effectExtent</c>, reserved around it as a picture's is; null when none.</summary>
    public ImageEffectExtent? EffectExtent { get; init; }

    /// <summary>Whether the text has a shadow effect.</summary>
    public bool HasShadow { get; init; }

    /// <summary>Whether the text has a reflection effect.</summary>
    public bool HasReflection { get; init; }

    /// <summary>Whether the text has a glow effect.</summary>
    public bool HasGlow { get; init; }

    /// <summary>The preset text transform/warp type.</summary>
    public WordArtTransform Transform { get; init; } = WordArtTransform.None;

    /// <summary>
    /// The warp's first adjust value (<c>a:prstTxWarp/a:avLst</c>) as a fraction of the text rect —
    /// how deep a chevron rises, how far a fade closes — or null for the preset's own default.
    /// </summary>
    public double? WarpAdjust { get; init; }

    /// <summary>
    /// The text rect's insets from the box (<c>wps:bodyPr</c>). An arched warp lays its path in the
    /// text rect, so the insets set the arch's width.
    /// </summary>
    public WordArtInsets Insets { get; init; } = WordArtInsets.Default;

    /// <summary>
    /// Alignment of the text INSIDE the box — its first paragraph's resolved <c>w:jc</c> — as opposed
    /// to <see cref="Alignment"/>, which places the box in the paragraph that holds it. An arched warp
    /// lays the text along its path by it: centred text sits about the apex, left-aligned text starts
    /// at the path's left end.
    /// </summary>
    public TextAlignment TextAlignment { get; init; } = TextAlignment.Left;

    /// <summary>This WordArt with its page fields read: their paragraph's runs, and the text they make.</summary>
    public WordArtElement WithFields(ParagraphElement paragraph) =>
        new()
        {
            Text = string.Concat(paragraph.Runs.Select(_ => _.Text)).Trim(),
            FieldParagraph = paragraph,
            WidthPoints = WidthPoints,
            HeightPoints = HeightPoints,
            FontFamily = FontFamily,
            FontSizePoints = FontSizePoints,
            Bold = Bold,
            Italic = Italic,
            FillColorHex = FillColorHex,
            OutlineColorHex = OutlineColorHex,
            OutlineWidthPoints = OutlineWidthPoints,
            BoxLineColorHex = BoxLineColorHex,
            BoxLineWidthPoints = BoxLineWidthPoints,
            BoxLineAlpha = BoxLineAlpha,
            BoxFillColorHex = BoxFillColorHex,
            BoxSubpaths = BoxSubpaths,
            BoxLayers = BoxLayers,
            BoxIsEllipse = BoxIsEllipse,
            Alignment = Alignment,
            SpacingBeforePoints = SpacingBeforePoints,
            SpacingAfterPoints = SpacingAfterPoints,
            HostParagraph = HostParagraph,
            EffectExtent = EffectExtent,
            HasShadow = HasShadow,
            HasReflection = HasReflection,
            HasGlow = HasGlow,
            Transform = Transform,
            WarpAdjust = WarpAdjust,
            Insets = Insets,
            TextAlignment = TextAlignment
        };
}
