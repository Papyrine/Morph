using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The fills a theme's format scheme offers, which a shape style's <c>a:fillRef</c> and a background's
/// <c>p:bgRef</c> pick from by index: 1 on for shapes (<c>a:fillStyleLst</c>), 1001 on for backgrounds
/// (<c>a:bgFillStyleLst</c>), and 0 or 1000 for no fill at all.
/// </summary>
sealed class ThemeFillStyles(ThemePart? themePart, ThemeColors? themeColors)
{
    const uint backgrounds = 1000;

    /// <summary>Whether the reference asks for no fill.</summary>
    public static bool IsNone(uint? index) =>
        index is null or 0 or backgrounds;

    /// <summary>
    /// The fill a style reference (<c>a:fillRef</c>, <c>p:bgRef</c>) points at, in the reference's own
    /// colour. A gradient whose stops cannot be read, and a picture, leave that colour as a plain fill.
    /// </summary>
    public ShapeFill Resolve(OpenXmlElement reference, uint? index)
    {
        if (IsNone(index) ||
            ShapeParser.ExtractSolidFillColor(reference, themeColors) is not { } color)
        {
            return ShapeFill.None;
        }

        return Fill(index, color) switch
        {
            A.SolidFill solid when ShapeParser.ExtractSolidFillColor(solid, themeColors) is { } shaded =>
                new(shaded, ShapeParser.ExtractSolidFillAlpha(solid)),
            A.GradientFill gradient when ShapeParser.ExtractGradientFill(gradient, themeColors) is { } blend =>
                new(null, Gradient: SlideGradient.AsDrawn(blend)),
            A.PatternFill pattern => new(null, Pattern: ShapeParser.ExtractPatternFill(pattern, themeColors)),
            _ => new(color)
        };
    }

    /// <summary>
    /// A copy of the fill at <paramref name="index"/> with <paramref name="colorHex"/> in place of its
    /// placeholder colour (<c>phClr</c>), each use of which keeps its own shading and opacity. Null
    /// when the theme has no such fill.
    /// </summary>
    public OpenXmlElement? Fill(uint? index, string colorHex)
    {
        var formats = themePart?.Theme?.ThemeElements?.FormatScheme;
        if (formats == null ||
            index is not { } wanted ||
            IsNone(wanted))
        {
            return null;
        }

        var background = wanted > backgrounds;
        var list = background ? (OpenXmlElement?) formats.BackgroundFillStyleList : formats.FillStyleList;
        var position = (int) (background ? wanted - backgrounds : wanted) - 1;
        if (list?.ChildElements.ElementAtOrDefault(position)?.CloneNode(true) is not { } fill)
        {
            return null;
        }

        foreach (var placeholder in fill.Descendants<A.SchemeColor>()
                     .Where(_ => _.Val?.Value == A.SchemeColorValues.PhColor)
                     .ToList())
        {
            var color = new A.RgbColorModelHex
            {
                Val = ShapeParser.ApplyLiteralColorTransforms(colorHex, placeholder)
            };
            if (placeholder.GetFirstChild<A.Alpha>() is { } alpha)
            {
                color.Append(alpha.CloneNode(true));
            }

            placeholder.Parent!.ReplaceChild(color, placeholder);
        }

        return fill;
    }
}
