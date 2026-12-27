using A = OfficeOpenXml.Drawing;

/// <summary>
/// Reads how a line goes round its corners.
/// </summary>
/// <remarks>
/// Word-probed and PowerPoint-probed (2026-12-28) with 32 shapes under 16pt lines, and Excel on those of them it
/// saves to a web page, the three agreeing throughout. A line's own join comes first, then that of the theme line
/// its style names (<c>a:lnRef</c>, none for index 0), and one that has neither is round. A mitre that says no
/// limit has one of 8, and a corner sharper than its limit is a bevel. Text boxes, pictures, groups, dashed lines
/// and connectors follow the same rules.
/// </remarks>
static class StrokeJoinReader
{
    /// <summary>
    /// The presets whose corners Word and PowerPoint draw out to a point where any other's would be round,
    /// even where the line says <c>a:round</c>. A bevel is a bevel on these too. Every preset was drawn without a
    /// join and with each of the three in both programs (2026-12-28), and each found the same 31.
    /// </summary>
    static readonly HashSet<A.ShapeTypeValues> pointed =
    [
        A.ShapeTypeValues.Plus,
        A.ShapeTypeValues.Cube,
        A.ShapeTypeValues.Moon,
        A.ShapeTypeValues.RightArrow,
        A.ShapeTypeValues.UpArrow,
        A.ShapeTypeValues.DownArrow,
        A.ShapeTypeValues.UpDownArrow,
        A.ShapeTypeValues.LeftUpArrow,
        A.ShapeTypeValues.BentUpArrow,
        A.ShapeTypeValues.StripedRightArrow,
        A.ShapeTypeValues.NotchedRightArrow,
        A.ShapeTypeValues.Chevron,
        A.ShapeTypeValues.LeftArrowCallout,
        A.ShapeTypeValues.LeftRightArrowCallout,
        A.ShapeTypeValues.UpDownArrowCallout,
        A.ShapeTypeValues.QuadArrowCallout,
        A.ShapeTypeValues.MathPlus,
        A.ShapeTypeValues.MathMinus,
        A.ShapeTypeValues.MathMultiply,
        A.ShapeTypeValues.MathEqual,
        A.ShapeTypeValues.MathNotEqual,
        A.ShapeTypeValues.Star4,
        A.ShapeTypeValues.Star5,
        A.ShapeTypeValues.Star8,
        A.ShapeTypeValues.Star10,
        A.ShapeTypeValues.Star12,
        A.ShapeTypeValues.Star16,
        A.ShapeTypeValues.Star24,
        A.ShapeTypeValues.Star32,
        A.ShapeTypeValues.EllipseRibbon,
        A.ShapeTypeValues.EllipseRibbon2
    ];

    /// <summary>
    /// The join of the line round a shape or a picture.
    /// </summary>
    /// <param name="properties">What holds the shape's <c>a:ln</c>.</param>
    /// <param name="style">What holds its <c>a:lnRef</c>, if anything does.</param>
    /// <param name="colors">The theme, for its line styles.</param>
    /// <param name="geometry">What holds its <c>a:prstGeom</c>, where that is not <paramref name="properties"/>.</param>
    public static StrokeJoin Read(OpenXmlElement? properties, OpenXmlElement? style, ThemeColors? colors, OpenXmlElement? geometry = null)
    {
        var join = Of(properties?.GetFirstChild<A.Outline>()) ??
                   Styled(style?.GetFirstChild<A.LineReference>(), colors) ??
                   StrokeJoin.Round;
        if (join.Kind == StrokeJoinKind.Round &&
            (geometry ?? properties)?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value is { } preset &&
            pointed.Contains(preset))
        {
            return StrokeJoin.Miter;
        }

        return join;
    }

    /// <summary>
    /// The join a line names itself, or null for one that names none: <c>a:ln</c>'s, or the same three elements
    /// under another name (<c>w14:textOutline</c>).
    /// </summary>
    public static StrokeJoin? Of(OpenXmlElement? line)
    {
        if (line == null)
        {
            return null;
        }

        foreach (var child in line.ChildElements)
        {
            switch (child.LocalName)
            {
                case "round":
                    return StrokeJoin.Round;
                case "bevel":
                    return StrokeJoin.Bevel;
                case "miter":
                    return int.TryParse(child.AttributeValue("lim"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var limit)
                        ? StrokeJoin.MiterTo(limit / 100000.0)
                        : StrokeJoin.Miter;
            }
        }

        return null;
    }

    // Index 0 is no line of the theme's
    static StrokeJoin? Styled(A.LineReference? reference, ThemeColors? colors)
    {
        if (reference?.Index?.Value is not { } index ||
            index == 0)
        {
            return null;
        }

        var joins = (colors ?? new()).LineStyleJoins;
        return index < joins.Count ? joins[(int) index] : null;
    }

    /// <summary>
    /// The join of a VML line, which only a <c>v:stroke</c> names. Word draws the corners of a rectangle, and of
    /// any shape of a <c>v:shapetype</c>, out to a point whatever <c>joinstyle</c> it says, and those of a WordArt
    /// as it says, round where it says nothing (probed 2026-12-28).
    /// </summary>
    public static StrokeJoin Vml(OpenXmlElement? stroke, bool isText)
    {
        var style = isText ? stroke?.AttributeValue("joinstyle") : "miter";
        return style switch
        {
            "miter" => double.TryParse(stroke?.AttributeValue("miterlimit"), NumberStyles.Float, CultureInfo.InvariantCulture, out var limit)
                ? StrokeJoin.MiterTo(limit)
                : StrokeJoin.Miter,
            "bevel" => StrokeJoin.Bevel,
            _ => StrokeJoin.Round
        };
    }
}
