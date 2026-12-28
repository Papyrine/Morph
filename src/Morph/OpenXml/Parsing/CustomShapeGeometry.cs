using A = OfficeOpenXml.Drawing;

/// <summary>
/// The geometry a shape has of its own (<c>a:custGeom</c>), worked out at the size it is drawn at, as
/// <see cref="PresetShapeGeometry"/> does a preset's.
/// </summary>
static class CustomShapeGeometry
{
    /// <summary>
    /// The contours a fill covers, or every one when none is filled, which is what a gradient runs over and what
    /// cuts a picture; they are wound to say by the nonzero rule which of them are holes. Null when these
    /// properties hold no geometry of the shape's own, or one that draws nothing.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? TryBuild(OpenXmlElement? properties, double widthPoints, double heightPoints)
    {
        if (properties?.GetFirstChild<A.CustomGeometry>() is not { } geometry)
        {
            return null;
        }

        var paths = Paths(geometry, widthPoints, heightPoints);
        var filled = paths.Where(_ => _.Filled).ToList();
        var contours = (filled.Count == 0 ? paths : filled)
            .SelectMany(_ => ContourNesting.WoundByDepth(_.Contours))
            .ToList();
        return contours.Count == 0 ? null : contours;
    }

    /// <summary>
    /// What the shape is painted in, bottom first; empty when its geometry draws nothing, and null when these
    /// properties hold no geometry of the shape's own.
    /// </summary>
    /// <remarks>
    /// Probed in PowerPoint 16, Word 16 and Excel 16 (2026-12-24), which agree. An <c>a:path</c> is filled by
    /// itself and by the even-odd rule: a contour in another of the same path is a hole whichever way either is
    /// wound, the middle of a five-pointed star is empty, and two paths one in the other are both filled, a
    /// translucent fill twice. Every fill is painted before the first line. A contour with no <c>a:close</c> is
    /// filled as if it had one and stroked without.
    /// </remarks>
    public static IReadOnlyList<ShapeLayer>? TryBuildLayers(OpenXmlElement? properties, double widthPoints, double heightPoints)
    {
        if (properties?.GetFirstChild<A.CustomGeometry>() is not { } geometry)
        {
            return null;
        }

        var paths = Paths(geometry, widthPoints, heightPoints);

        // Most geometries are one path of one kind of contour, whose line can go with its fill
        if (paths is [{Filled: true, Stroked: true, Contours.Count: > 0} only] &&
            (only.Closed.Count == 0 || only.Open.Count == 0) &&
            only.Contours.All(CanBeFilled))
        {
            return [new(only.Contours, Filled: true, Stroked: true, Open: only.Closed.Count == 0, only.Shade, EvenOdd: true, LineCentred: only.LineCentred)];
        }

        var layers = new List<ShapeLayer>();
        foreach (var path in paths.Where(_ => _.Filled))
        {
            var contours = path.Contours.Where(CanBeFilled).ToList();
            if (contours.Count > 0)
            {
                layers.Add(new(contours, Filled: true, Stroked: false, Shade: path.Shade, EvenOdd: true));
            }
        }

        foreach (var path in paths.Where(_ => _.Stroked))
        {
            if (path.Closed.Count > 0)
            {
                layers.Add(new(path.Closed, Filled: false, Stroked: true, LineCentred: path.LineCentred));
            }

            if (path.Open.Count > 0)
            {
                layers.Add(new(path.Open, Filled: false, Stroked: true, Open: true, LineCentred: path.LineCentred));
            }
        }

        return layers;

        static bool CanBeFilled(IReadOnlyList<(double X, double Y)> contour) =>
            contour.Count > 2;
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
        var paths = list.Elements<A.Path>().Select(_ => new CustomShapePath(_, guides, widthPoints, heightPoints)).ToList();
        return paths.Any(_ => _.IsBroken) ? [] : paths;
    }

    static ShapeGuides Guides(A.CustomGeometry geometry, double widthPoints, double heightPoints)
    {
        var guides = new ShapeGuides(widthPoints * OoxmlUnits.EmusPerPoint, heightPoints * OoxmlUnits.EmusPerPoint);
        guides.Read(geometry.GetFirstChild<A.AdjustValueList>());
        guides.Read(geometry.GetFirstChild<A.ShapeGuideList>());
        return guides;
    }
}
