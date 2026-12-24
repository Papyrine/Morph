/// <summary>
/// What a part of a chart is filled with (<c>c:spPr</c>): a colour, a gradient, a pattern or a picture. Every
/// column, slice, area, bubble, marker and legend key takes the whole of it over a box of its own, but a
/// pattern, whose cells are the page's: read off PowerPoint 16 (2026-12-24) in ten kinds of chart, with a
/// gradient at 0, 45 and 90 degrees and out of a circle, a pattern, and a picture stretched and tiled.
/// </summary>
/// <param name="ColorHex">
/// The one colour that stands for it where only one can be drawn, in a line or on a 3-D shape's faces: a
/// gradient's or a pattern's average. A picture has none.
/// </param>
sealed record ChartPaint(string? ColorHex)
{
    /// <summary>A colour's opacity: a bubble chart's bubbles are 75% opaque.</summary>
    public double Alpha { get; init; } = 1;

    public GradientFill? Gradient { get; init; }

    public PatternFill? Pattern { get; init; }

    public PictureFill? Picture { get; init; }
}
