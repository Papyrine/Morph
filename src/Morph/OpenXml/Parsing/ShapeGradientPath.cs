using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The parts of an <c>a:gradFill</c> that say where it runs besides its angle: its path, the focus of that,
/// the box it runs over and whether it turns with its shape.
/// </summary>
static class ShapeGradientPath
{
    /// <summary>
    /// The presets whose own outline <c>path="shape"</c> does not follow: PowerPoint 16 draws the circle's
    /// gradient in them, as it does in every custom geometry. Found by drawing all 185 presets both ways and
    /// comparing (2026-12-24); the others follow their outline.
    /// </summary>
    static readonly HashSet<string> circular = new(StringComparer.Ordinal)
    {
        "bentArrow",
        "bentConnector2",
        "bentConnector3",
        "bentConnector4",
        "bentConnector5",
        "bentUpArrow",
        "blockArc",
        "bracePair",
        "chevron",
        "circularArrow",
        "cloudCallout",
        "cornerTabs",
        "curvedConnector2",
        "curvedConnector3",
        "curvedConnector4",
        "curvedConnector5",
        "curvedDownArrow",
        "curvedLeftArrow",
        "curvedRightArrow",
        "curvedUpArrow",
        "donut",
        "doubleWave",
        "downArrow",
        "downArrowCallout",
        "ellipseRibbon",
        "ellipseRibbon2",
        "flowChartDisplay",
        "flowChartDocument",
        "flowChartMagneticDisk",
        "flowChartMultidocument",
        "flowChartPunchedTape",
        "funnel",
        "horizontalScroll",
        "leftArrow",
        "leftArrowCallout",
        "leftBrace",
        "leftCircularArrow",
        "leftRightArrow",
        "leftRightArrowCallout",
        "leftRightCircularArrow",
        "leftRightRibbon",
        "leftRightUpArrow",
        "leftUpArrow",
        "lightningBolt",
        "lineInv",
        "mathDivide",
        "mathNotEqual",
        "moon",
        "noSmoking",
        "notchedRightArrow",
        "plaqueTabs",
        "quadArrow",
        "quadArrowCallout",
        "ribbon",
        "ribbon2",
        "rightArrow",
        "rightArrowCallout",
        "rightBrace",
        "smileyFace",
        "squareTabs",
        "stripedRightArrow",
        "sun",
        "swooshArrow",
        "upArrow",
        "upArrowCallout",
        "upDownArrow",
        "upDownArrowCallout",
        "uturnArrow",
        "verticalScroll",
        "wave",
        "wedgeEllipseCallout",
        "wedgeRectCallout",
        "wedgeRoundRectCallout"
    };

    /// <summary>The gradient with what the element says of its path and its box.</summary>
    public static GradientFill Read(GradientFill gradient, A.GradientFill element)
    {
        var path = element.GetFirstChild<A.PathGradientFill>();
        return gradient with
        {
            Path = path == null ? null : Kind(path),
            Focus = path?.GetFirstChild<A.FillToRectangle>() is { } focus ? Box(focus) : GradientBox.Centre,
            Tile = element.GetFirstChild<A.TileRectangle>() is { } tile ? Outside(Box(tile)) : default,
            TurnsWithShape = element.RotateWithShape?.Value != false
        };
    }

    /// <summary>
    /// The gradient as it runs in a shape of these properties: one that follows its shape's outline is a
    /// circle's where Office does not follow that outline.
    /// </summary>
    public static GradientFill? In(GradientFill? gradient, OpenXmlElement? shapeProperties)
    {
        if (gradient is not {Path: GradientPath.Outline} ||
            shapeProperties == null)
        {
            return gradient;
        }

        if (shapeProperties.GetFirstChild<A.CustomGeometry>() != null ||
            shapeProperties.GetFirstChild<A.PresetGeometry>()?.Preset?.InnerText is { } preset && circular.Contains(preset))
        {
            return gradient with
            {
                Path = GradientPath.Circle
            };
        }

        return gradient;
    }

    static GradientPath Kind(A.PathGradientFill path) =>
        path.Path?.InnerText switch
        {
            "circle" => GradientPath.Circle,
            "rect" => GradientPath.Rectangle,
            _ => GradientPath.Outline
        };

    static GradientBox Box(A.RelativeRectangleType rectangle) =>
        new(
            Fraction(rectangle.Left),
            Fraction(rectangle.Top),
            Fraction(rectangle.Right),
            Fraction(rectangle.Bottom));

    // Only what reaches outside the shape: a box inside it is repeated to fill the shape, which is not drawn
    static GradientBox Outside(GradientBox tile) =>
        new(
            Math.Min(tile.Left, 0),
            Math.Min(tile.Top, 0),
            Math.Min(tile.Right, 0),
            Math.Min(tile.Bottom, 0));

    static double Fraction(Int32Value? value) =>
        (value?.Value ?? 0) / 100000.0;
}
