/// <summary>
/// What a gradient that does not run along a line runs out to from its focus (<c>a:path/@path</c>).
/// </summary>
enum GradientPath
{
    /// <summary>The circle through the corners of the box the gradient runs over.</summary>
    Circle,

    /// <summary>The sides of the box the gradient runs over.</summary>
    Rectangle,

    /// <summary>
    /// The shape's own outline. Office follows a rectangle's, an ellipse's and some presets' alone; for any
    /// other shape the parser reads <see cref="Circle"/> in its place (<c>ShapeGradientPath</c>).
    /// </summary>
    Outline
}
