using A = OfficeOpenXml.Drawing;

/// <summary>
/// The outline of an <c>a:prstGeom</c> shape, worked out from its <see cref="PresetShapeDefinition"/> with
/// the shape's own <c>a:avLst</c> handles, as the unit-square contours
/// <see cref="ShapeParser.ExtractSubpaths"/> makes of an <c>a:custGeom</c>. It is worked out at the shape's
/// size, since corners and arrowheads follow the shorter side.
/// </summary>
static class PresetShapeGeometry
{
    /// <summary>
    /// The contours a preset's fill covers, or null for a rectangle, an ellipse and a straight line, which the
    /// painters draw themselves, for a preset that is not known and for a box without a size.
    /// <paramref name="width"/> and <paramref name="height"/> may be in any unit.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? TryBuild(A.PresetGeometry? prstGeom, double width, double height)
    {
        if (Paths(prstGeom, width, height) is not { } paths)
        {
            return null;
        }

        var filled = paths.Where(_ => _.Filled).ToList();
        if (filled.Count == 0)
        {
            return [.. paths.SelectMany(_ => _.Closed.Concat(_.Open))];
        }

        // What is painted over the first path, inside it, takes nothing from the outline
        var outline = new List<IReadOnlyList<(double X, double Y)>>(filled[0].Closed);
        foreach (var path in filled.Skip(1))
        {
            outline.AddRange(path.Closed.Where(_ => !Within(_, filled[0].Closed[0])));
        }

        return outline;
    }

    /// <summary>
    /// The layers of a preset that is not painted in one closed path, bottom first, or null when
    /// <see cref="TryBuild"/> says all there is.
    /// </summary>
    public static IReadOnlyList<ShapeLayer>? TryBuildLayers(A.PresetGeometry? prstGeom, double width, double height)
    {
        if (Paths(prstGeom, width, height) is not { } paths ||
            paths is [{Filled: true, Stroked: true, Shade: 0, Open.Count: 0}])
        {
            return null;
        }

        // PowerPoint runs a shape-path gradient out to the edges of the whole, through a cube's faces, a bevel's
        // and an action button's sign alike. The one preset of them all it does not is the can, whose body
        // fades to the rim of its lid
        var ownEdges = prstGeom?.Preset?.Value == A.ShapeTypeValues.Can;
        var layers = new List<ShapeLayer>();
        foreach (var path in paths)
        {
            if (path.Closed.Count > 0)
            {
                layers.Add(new(path.Closed, path.Filled, path.Stroked, Shade: path.Shade, HasOwnEdges: ownEdges, LineCentred: path.LineCentred));
            }

            if (path.Open.Count > 0)
            {
                layers.Add(new(path.Open, path.Filled, path.Stroked, Open: true, path.Shade, LineCentred: path.LineCentred));
            }
        }

        return layers;
    }

    /// <summary>
    /// How far in from each side of its box a preset's text rectangle stands, before the body's own insets:
    /// Office sets text in the shaft of an arrow and in the rectangle inside an ellipse, not in their boxes
    /// (simple-corporate-yellow-standard-invoice's LOGO, in a flowChartDocument).
    /// Nothing for a preset that is not known.
    /// </summary>
    public static WordArtInsets TextInsets(A.PresetGeometry? prstGeom, double width, double height)
    {
        if (width <= 0 ||
            height <= 0 ||
            Definition(prstGeom)?.TextBox(width, height, ReadAdjustments(prstGeom!)) is not { } box)
        {
            return default;
        }

        return new(box.Left, box.Top, width - box.Right, height - box.Bottom);
    }

    static PresetShapeDefinition? Definition(A.PresetGeometry? prstGeom) =>
        prstGeom?.Preset?.Value is { } preset
            ? PresetShapeDefinition.Find(((IEnumValue) preset).Value)
            : null;

    static IReadOnlyList<PresetShapePath>? Paths(A.PresetGeometry? prstGeom, double width, double height)
    {
        if (width <= 0 ||
            height <= 0 ||
            prstGeom?.Preset?.Value is not { } preset ||
            preset == A.ShapeTypeValues.Rectangle ||
            preset == A.ShapeTypeValues.Ellipse)
        {
            return null;
        }

        return Definition(prstGeom)?.Paths(width, height, ReadAdjustments(prstGeom));
    }

    static bool Within(IReadOnlyList<(double X, double Y)> contour, IReadOnlyList<(double X, double Y)> outer) =>
        contour.Min(_ => _.X) >= outer.Min(_ => _.X) &&
        contour.Max(_ => _.X) <= outer.Max(_ => _.X) &&
        contour.Min(_ => _.Y) >= outer.Min(_ => _.Y) &&
        contour.Max(_ => _.Y) <= outer.Max(_ => _.Y);

    /// <summary>Reads <c>a:avLst/a:gd</c> values, e.g. <c>fmla="val 16667"</c>, keyed by guide name.</summary>
    static Dictionary<string, double> ReadAdjustments(A.PresetGeometry prstGeom)
    {
        var adjustments = new Dictionary<string, double>(StringComparer.Ordinal);
        var avList = prstGeom.GetFirstChild<A.AdjustValueList>();
        if (avList == null)
        {
            return adjustments;
        }

        foreach (var guide in avList.Elements<A.ShapeGuide>())
        {
            var name = guide.Name?.Value;
            var formula = guide.Formula?.Value;
            if (name == null || formula == null || !formula.StartsWith("val ", StringComparison.Ordinal))
            {
                continue;
            }

            if (double.TryParse(formula.AsSpan(4), NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
            {
                adjustments[name] = value;
            }
        }

        return adjustments;
    }
}
