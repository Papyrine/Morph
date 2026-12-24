using A = DocumentFormat.OpenXml.Drawing;
using WPS = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

/// <summary>
/// The preset geometry of a text box that takes its size from its text: its outline and the room it has for
/// text hang on its size, which only the layout knows (<see cref="TextBoxSize"/>).
/// </summary>
sealed class TextBoxGeometry
{
    readonly WPS.ShapeProperties properties;

    TextBoxGeometry(A.PresetGeometry geometry) =>
        properties = new((A.PresetGeometry) geometry.CloneNode(true));

    /// <summary>The geometry of a shape, or null for one that is the same at any size.</summary>
    public static TextBoxGeometry? Of(WPS.ShapeProperties? properties)
    {
        if (properties?.GetFirstChild<A.PresetGeometry>() is not { } geometry ||
            geometry.Preset?.Value == A.ShapeTypeValues.Rectangle)
        {
            return null;
        }

        return new(geometry);
    }

    /// <inheritdoc cref="ShapeParser.TextBoxOutline"/>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Outline(double width, double height) =>
        ShapeParser.TextBoxOutline(properties, width, height);

    /// <inheritdoc cref="ShapeParser.Layers"/>
    public IReadOnlyList<ShapeLayer>? Layers(double width, double height) =>
        ShapeParser.Layers(properties, width, height);

    /// <inheritdoc cref="PresetShapeGeometry.TextInsets"/>
    public WordArtInsets Insets(double width, double height) =>
        PresetShapeGeometry.TextInsets(properties.GetFirstChild<A.PresetGeometry>(), width, height);
}
