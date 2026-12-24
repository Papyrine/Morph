using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// The geometry a shape has of its own (<c>a:custGeom</c>), worked out at the size it is drawn at, as
/// <see cref="PresetShapeGeometry"/> does a preset's.
/// </summary>
static class CustomShapeGeometry
{
    /// <summary>
    /// The contours of the whole shape, or null when these properties hold no geometry of the shape's own, or
    /// one with no contour of <paramref name="minContourPoints"/> points.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? TryBuild(OpenXmlElement? properties, double widthPoints, double heightPoints, int minContourPoints)
    {
        if (properties?.GetFirstChild<A.CustomGeometry>() is not { } geometry)
        {
            return null;
        }

        var contours = Paths(geometry, widthPoints, heightPoints)
            .SelectMany(_ => _.Contours)
            .Where(_ => _.Count >= minContourPoints)
            .ToList();
        return contours.Count == 0 ? null : contours;
    }

    /// <summary>
    /// How far in from each side of its box the geometry's <c>a:rect</c> stands, before the body's own insets.
    /// It may reach outside the box. It is in the shape's own units whatever grid its paths have.
    /// </summary>
    /// <remarks>
    /// Nothing for a rectangle without a size, which Office sets no text in that can be read: Word shows none,
    /// and PowerPoint one line that runs on from the corner (2026-12-24). Files written by others say so for
    /// want of one.
    /// </remarks>
    public static WordArtInsets TextInsets(A.CustomGeometry geometry, double widthPoints, double heightPoints)
    {
        if (geometry.GetFirstChild<A.Rectangle>() is not { } rectangle)
        {
            return default;
        }

        var guides = Guides(geometry, widthPoints, heightPoints);
        if (!guides.TryRead(rectangle.Left?.Value, out var left) ||
            !guides.TryRead(rectangle.Top?.Value, out var top) ||
            !guides.TryRead(rectangle.Right?.Value, out var right) ||
            !guides.TryRead(rectangle.Bottom?.Value, out var bottom) ||
            right <= left ||
            bottom <= top)
        {
            return default;
        }

        return new(
            left.EmuToPoints(),
            top.EmuToPoints(),
            widthPoints - right.EmuToPoints(),
            heightPoints - bottom.EmuToPoints());
    }

    static List<CustomShapePath> Paths(A.CustomGeometry geometry, double widthPoints, double heightPoints)
    {
        if (geometry.GetFirstChild<A.PathList>() is not { } list)
        {
            return [];
        }

        var guides = Guides(geometry, widthPoints, heightPoints);
        return [.. list.Elements<A.Path>().Select(_ => new CustomShapePath(_, guides, widthPoints, heightPoints))];
    }

    static ShapeGuides Guides(A.CustomGeometry geometry, double widthPoints, double heightPoints)
    {
        var guides = new ShapeGuides(widthPoints * OoxmlUnits.EmusPerPoint, heightPoints * OoxmlUnits.EmusPerPoint);
        guides.Read(geometry.GetFirstChild<A.AdjustValueList>());
        guides.Read(geometry.GetFirstChild<A.ShapeGuideList>());
        return guides;
    }
}
