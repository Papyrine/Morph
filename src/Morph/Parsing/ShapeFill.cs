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
}
