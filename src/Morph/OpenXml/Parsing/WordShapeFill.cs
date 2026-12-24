using A = DocumentFormat.OpenXml.Drawing;
using WPG = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// What a Word shape is filled with when it is not a picture: the fill its own properties hold, or else the
/// theme's fill its style points at (<c>wps:style/a:fillRef</c>).
/// </summary>
/// <remarks>
/// Word-probed (2026-12-24) on boxes with text and bare shapes, floating, in a line and in a group, all alike.
/// The reference's index picks the fill: 0 is none, 1 the theme's solid one and 2 and 3 its gradients, each in
/// the reference's colour. Any fill of the shape's own wins over the style, <c>a:noFill</c> among them.
/// </remarks>
static class WordShapeFill
{
    /// <summary>The fill the shape is drawn with; none for one filled with a picture.</summary>
    public static ShapeFill Read(WPS.WordprocessingShape shape, ThemePart? theme, ThemeColors? colors)
    {
        var properties = shape.GetFirstChild<WPS.ShapeProperties>();
        switch (Own(properties))
        {
            case A.NoFill or A.BlipFill:
                return ShapeFill.None;
            case A.SolidFill solid:
                return Solid(solid, colors);
            case A.GradientFill gradient when ShapeParser.ExtractGradientFill(gradient, colors, properties) is { } blend:
                return new(null, Gradient: blend);
            case A.PatternFill pattern:
                return new(null, Pattern: ShapeParser.ExtractPatternFill(pattern, colors));
            case A.GroupFill when Group(shape) is { } group:
                return Solid(group, colors);
        }

        if (shape.GetFirstChild<WPS.ShapeStyle>()?.FillReference is not { } reference)
        {
            return ShapeFill.None;
        }

        return new ThemeFillStyles(theme, colors).Resolve(reference, reference.Index?.Value).In(properties);
    }

    /// <summary>
    /// The colour the shape's automatic text is set against: its own fill's, or the average of its own gradient
    /// or pattern. Null for a shape with none, and for one filled by its style or with a picture: Word sets
    /// automatic text black on a black fill of the style's.
    /// </summary>
    /// <remarks>
    /// Word-probed (2026-12-24): black to <c>747474</c> (58 on average) turns the text white and black to
    /// <c>787878</c> (60) does not, whichever way round, and black to <c>787878</c> and back does wherever the
    /// middle stop stands. White on black at 20% (<c>pct20</c>) turns it white and at 25% does not.
    /// </remarks>
    public static string? Ground(WPS.WordprocessingShape shape, ThemeColors? colors) =>
        Own(shape.GetFirstChild<WPS.ShapeProperties>()) switch
        {
            A.SolidFill solid => Solid(solid, colors).ColorHex,
            A.GradientFill gradient => ShapeParser.ReadGradientFill(gradient, colors)?.Average().ColorHex,
            A.PatternFill pattern => ShapeParser.ExtractPatternFill(pattern, colors).Average(),
            A.GroupFill when Group(shape) is { } group => Solid(group, colors).ColorHex,
            _ => null
        };

    /// <summary>The plain colour that stands for a fill where only a colour is read.</summary>
    public static string? PlainColor(this ShapeFill fill) =>
        fill.ColorHex ??
        fill.Gradient?.StartColorHex ??
        fill.Pattern?.Average();

    /// <summary>
    /// Resolves <c>a:grpFill</c>: a group child deferring its fill to the group takes the fill of
    /// the nearest ancestor group that carries one. Wrapper groups without any fill element are
    /// looked through (labels/07 nests its collage clusters two wrappers deep); an ancestor with a
    /// concrete non-solid fill (gradient/blip/noFill) stops the walk — the kind is unsupported by
    /// this path and inheriting from higher up would paint the wrong colour.
    /// </summary>
    public static A.SolidFill? Group(WPS.WordprocessingShape shape)
    {
        foreach (var ancestor in shape.Ancestors())
        {
            if (ancestor is not WPG.GroupShape &&
                ancestor is not WPG.WordprocessingGroup)
            {
                continue;
            }

            if (Own(ancestor.GetFirstChild<WPG.GroupShapeProperties>()) is { } fill and not A.GroupFill)
            {
                return fill as A.SolidFill;
            }
        }

        return null;
    }

    // The one fill the properties hold.
    static OpenXmlElement? Own(OpenXmlElement? properties) =>
        properties?.ChildElements.FirstOrDefault(_ =>
            _ is A.NoFill or A.SolidFill or A.GradientFill or A.PatternFill or A.BlipFill or A.GroupFill);

    static ShapeFill Solid(A.SolidFill fill, ThemeColors? colors)
    {
        var color = fill.FirstChild switch
        {
            // Word caches the resolved value of a system colour in @lastClr; @val ("window", "windowText")
            // names a colour of the host's screen, which a document's renderer must not look up.
            A.SystemColor {LastColor.HasValue: true} system =>
                ShapeParser.ApplyLiteralColorTransforms(system.LastColor.Value!, system),

            // However faint: labels/04's hexagons are of a colour 1% opaque, which Word draws.
            A.SchemeColor {Val.HasValue: true} scheme when colors != null =>
                colors.ResolveColor(((IEnumValue) scheme.Val.Value).Value, ShapeParser.ExtractColorTransforms(scheme)),
            _ => ShapeParser.ExtractSolidFillColor(fill, colors)
        };
        return color == null ? ShapeFill.None : new(color, ShapeParser.ExtractSolidFillAlpha(fill));
    }
}
