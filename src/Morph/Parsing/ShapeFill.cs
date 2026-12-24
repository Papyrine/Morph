/// <summary>
/// What a slide's shape is filled with when it is not a picture: a colour, a gradient or a pattern, or
/// nothing.
/// </summary>
readonly record struct ShapeFill(string? ColorHex, double Alpha = 1, GradientFill? Gradient = null, PatternFill? Pattern = null)
{
    public static ShapeFill None { get; } = new(null);

    public bool IsNone =>
        ColorHex == null &&
        Gradient == null &&
        Pattern == null;

    /// <summary>The fill as a shape of these properties draws it (<see cref="ShapeGradientPath.In"/>).</summary>
    public ShapeFill In(OpenXmlElement? shapeProperties) =>
        this with
        {
            Gradient = ShapeGradientPath.In(Gradient, shapeProperties)
        };

    /// <summary>
    /// The one colour that stands for the fill where only one can be drawn, <c>AARRGGBB</c> where it is not
    /// opaque: a gradient's or a pattern's average.
    /// </summary>
    public string? OneColor() =>
        ColorHex?.WithOpacity(Alpha) ??
        Pattern?.Average() ??
        SlideGradient.Average(Gradient);
}
