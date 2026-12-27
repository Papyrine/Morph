/// <summary>
/// What the painters share of a run's Word 2010 text effects: where <c>w14:shadow</c> puts its copy of
/// the glyphs and how opaque it draws it. The outline (<c>w14:textOutline</c>) is a stroke of
/// <see cref="TextOutline.WidthPoints"/> centred on the glyph outlines, over the fill, and hollow text
/// (<c>w:outline</c>) is such a stroke with no fill.
/// </summary>
static class TextEffectGeometry
{
    /// <summary>
    /// The shadow a run is drawn with. Text with no fill of its own (<c>w14:noFill</c>) casts none, though it
    /// declares one (Word 16, 2026-12-24).
    /// </summary>
    public static TextShadow? DrawnShadow(RunProperties properties) =>
        properties is {Gradient: null, ColorHex: ['0', '0', _, _, _, _, _, _]} ? null : properties.Shadow;

    /// <summary>
    /// The shadow's offset in points from glyphs of this size, along its direction (0 is right, 90 down).
    /// The distance a shadow declares is what it has at 72pt, and at any other size it goes by the size to
    /// the power of two thirds. Read off Word 16's XPS (2026-12-27, Arial at 8, 12, 20, 28, 40, 56, 72, 96
    /// and 144pt, distances of 3 to 24pt): 0.23 of the distance at 8pt, 0.30 at 12, 0.52 at 28, 0.84 at 56,
    /// 0.99 at 72, 1.21 at 96 and 1.59 at 144, whatever the distance and the direction.
    /// </summary>
    public static (double X, double Y) ShadowOffset(TextShadow shadow, double sizePoints)
    {
        var radians = shadow.DirectionDegrees * Math.PI / 180;
        var distance = shadow.DistancePoints * Math.Cbrt(sizePoints / 72 * (sizePoints / 72));
        return (distance * Math.Cos(radians), distance * Math.Sin(radians));
    }

    /// <summary>
    /// How thick Word draws the line hollow text (<c>w:outline</c>) is made of, whatever the size of the
    /// text: 0.6pt, a pixel of its 120-dpi grid (Word 16's XPS, 2026-12-27, Arial at 12 to 96pt).
    /// </summary>
    public const double HollowStrokePoints = 0.6;

    /// <summary>
    /// The outline a run is drawn with, and whether it is drawn with nothing inside it: hollow text's own, in
    /// the text's colour, where the run has no outline of Word 2010's, which goes over it.
    /// </summary>
    public static (TextOutline? Outline, bool Hollow) DrawnOutline(RunProperties properties)
    {
        if (!properties.OutlineOnly ||
            properties.Outline != null ||
            properties.Gradient != null)
        {
            return (properties.Outline, false);
        }

        return (
            new()
            {
                ColorHex = properties.ColorHex ?? "000000",
                WidthPoints = HollowStrokePoints,
                Join = StrokeJoin.Round
            },
            true);
    }

    /// <summary>The shadow's alpha, 0 to 255.</summary>
    public static byte ShadowAlpha(TextShadow shadow) =>
        (byte) Math.Round(Math.Clamp(shadow.AlphaPercent, 0, 100) * 2.55);
}
