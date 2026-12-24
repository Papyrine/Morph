using A = DocumentFormat.OpenXml.Drawing;

/// <summary>
/// Builds the outline contours for the <c>a:prstGeom</c> presets the corpus uses beyond the
/// natively-rendered <c>rect</c>/<c>ellipse</c>/<c>line</c>: hexagon, roundRect, plaque, octagon,
/// star5, frame and round2SameRect. Each builder evaluates the ECMA-376 preset formulas (with the
/// shape's <c>a:avLst</c> adjust values over the spec defaults) in the shape's own width/height
/// space — corner radii derive from <c>min(width, height)</c>, so they stay circular on
/// non-square shapes — then normalizes to the same unit-square contour lists
/// <see cref="ShapeParser.ExtractSubpaths"/> produces for <c>a:custGeom</c>. Arcs are flattened
/// to short segments, matching the custom-geometry pipeline every backend already renders.
/// </summary>
static class PresetShapeGeometry
{
    /// <summary>
    /// How far in from each side of its box a preset sets its text (the preset's <c>a:rect</c>), before the
    /// body's own insets: an ellipse's text stands in the rectangle inscribed at 45 degrees, a round
    /// rectangle's clear of its corners and a triangle's in its lower half. Word-probed (2026-12-24, boxes
    /// of 300x200pt): the first word of every preset here stood where its rectangle puts it. Zero for a
    /// rectangle, for a preset whose contours are not built here, which draws as its box, and for a block
    /// arc's.
    /// </summary>
    public static WordArtInsets TextInsets(A.PresetGeometry? geometry, double width, double height)
    {
        if (geometry?.Preset?.Value is not { } preset || width <= 0 || height <= 0)
        {
            return default;
        }

        // What 45 degrees of a quarter circle leaves of its radius: 1 - cos 45.
        const double corner = 0.29289;
        var adjustments = ReadAdjustments(geometry);
        var side = Math.Min(width, height);

        double Share(string name, double fallback, double max) =>
            side * Pin(0, Adjustment(adjustments, name, fallback), max) / 100000;

        static WordArtInsets Even(double across, double down) => new(across, down, across, down);

        if (preset == A.ShapeTypeValues.Ellipse ||
            preset == A.ShapeTypeValues.Donut)
        {
            return Even(width / 2 * corner, height / 2 * corner);
        }

        if (preset == A.ShapeTypeValues.RoundRectangle)
        {
            var inset = CornerRadius(width, height, adjustments) * corner;
            return Even(inset, inset);
        }

        if (preset == A.ShapeTypeValues.Round2SameRectangle)
        {
            var top = Share("adj1", 16667, 50000) * corner;
            var bottom = Share("adj2", 0, 50000) * corner;
            var across = Math.Max(top, bottom);
            return new(across, top, across, bottom);
        }

        if (preset == A.ShapeTypeValues.Plaque)
        {
            var inset = Share("adj", 16667, 50000) * (1 - corner);
            return Even(inset, inset);
        }

        if (preset == A.ShapeTypeValues.Octagon)
        {
            var inset = Share("adj", 29289, 50000) / 2;
            return Even(inset, inset);
        }

        if (preset == A.ShapeTypeValues.Frame)
        {
            var inset = Share("adj1", 12500, 50000);
            return Even(inset, inset);
        }

        if (preset == A.ShapeTypeValues.Hexagon)
        {
            // The steeper the hexagon's sides, the further its text reaches into them.
            var half = 25000 * width / side;
            var adjusted = Pin(0, Adjustment(adjustments, "adj", 25000), 2 * half);
            var twelfths = adjusted > half
                ? 4 + 3 * (adjusted - half) / -half
                : 2 + 2 * adjusted / half;
            return Even(width * twelfths / 24, height * twelfths / 24);
        }

        if (preset == A.ShapeTypeValues.Triangle)
        {
            var left = width * Pin(0, Adjustment(adjustments, "adj", 50000), 100000) / 200000;
            return new(left, height / 2, width / 2 - left, 0);
        }

        if (preset == A.ShapeTypeValues.RightTriangle)
        {
            return new(width / 12, height * 7 / 12, width * 5 / 12, height / 12);
        }

        if (preset == A.ShapeTypeValues.HomePlate)
        {
            return new(0, 0, Share("adj", 50000, 100000 * width / side) / 2, 0);
        }

        if (preset == A.ShapeTypeValues.Chevron)
        {
            var point = Share("adj", 50000, 100000 * width / side);
            if (point >= width / 2)
            {
                return default;
            }

            return new(point, 0, point, 0);
        }

        if (preset == A.ShapeTypeValues.Corner)
        {
            // The text takes the longer arm of the L.
            if (width > height)
            {
                return new(0, height - Share("adj1", 50000, 100000 * height / side), 0, 0);
            }

            return new(0, 0, width - Share("adj2", 50000, 100000 * width / side), 0);
        }

        if (preset == A.ShapeTypeValues.Star5)
        {
            // The pentagon between the star's points: its shoulders, and the foot between its legs.
            var inner = Pin(0, Adjustment(adjustments, "adj", 19098), 50000) / 50000;
            var acrossRadius = width / 2 * Adjustment(adjustments, "hf", 105146) / 100000;
            var downRadius = height / 2 * Adjustment(adjustments, "vf", 110557) / 100000;
            var across = width / 2 - acrossRadius * inner * Math.Cos(Math.PI / 10);
            return new(
                across,
                downRadius - downRadius * inner * Math.Sin(3 * Math.PI / 10),
                across,
                height - downRadius - downRadius * inner);
        }

        return default;
    }

    /// <summary>
    /// Contours for a supported preset, or null when the preset is unknown (callers keep their
    /// rect fallback) or the box is degenerate. <paramref name="width"/>/<paramref name="height"/>
    /// only need a consistent unit (points and EMU both work) — the result is normalized.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<(double X, double Y)>>? TryBuild(A.PresetGeometry? prstGeom, double width, double height)
    {
        if (prstGeom?.Preset?.Value is not { } preset || width <= 0 || height <= 0)
        {
            return null;
        }

        var adjustments = ReadAdjustments(prstGeom);

        var contours = preset switch
        {
            _ when preset == A.ShapeTypeValues.Hexagon => Hexagon(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.RoundRectangle => RoundRect(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Plaque => Plaque(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Octagon => Octagon(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Star5 => Star5(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Frame => Frame(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Round2SameRectangle => Round2SameRect(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Triangle => Triangle(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.RightTriangle => Single([(0, height), (0, 0), (width, height)]),
            _ when preset == A.ShapeTypeValues.Chevron => Chevron(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.HomePlate => HomePlate(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Corner => Corner(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.Donut => Donut(width, height, adjustments),
            _ when preset == A.ShapeTypeValues.BlockArc => BlockArc(width, height, adjustments),
            _ => null
        };

        if (contours == null)
        {
            return null;
        }

        // Normalize into the unit square the renderers scale back into the shape's box.
        var normalized = new List<IReadOnlyList<(double X, double Y)>>(contours.Count);
        foreach (var contour in contours)
        {
            var points = new List<(double X, double Y)>(contour.Count);
            foreach (var (pointX, pointY) in contour)
            {
                points.Add((pointX / width, pointY / height));
            }

            normalized.Add(points);
        }

        return normalized;
    }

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

    static double Adjustment(Dictionary<string, double> adjustments, string name, double fallback) =>
        adjustments.GetValueOrDefault(name, fallback);

    static double Pin(double min, double value, double max) => Math.Clamp(value, min, max);

    /// <summary>
    /// Appends a flattened circular arc. Angles are degrees in screen coordinates (y down,
    /// 0° = +x, 90° = +y); the sweep is clockwise-positive like the OOXML arc convention.
    /// </summary>
    static void AddArc(List<(double X, double Y)> contour, double centerX, double centerY, double radius, double startDegrees, double sweepDegrees)
    {
        const int segments = 8;
        for (var step = 0; step <= segments; step++)
        {
            var angle = (startDegrees + sweepDegrees * step / segments) * Math.PI / 180;
            contour.Add((centerX + radius * Math.Cos(angle), centerY + radius * Math.Sin(angle)));
        }
    }

    static List<IReadOnlyList<(double X, double Y)>> Single(List<(double X, double Y)> contour) => [contour];

    // Flat-topped hexagon: left/right points on the vertical centre, top/bottom edges inset by
    // adj (of min-side). ECMA guides: a = pin(0, adj, 50000*w/ss); x1 = ss*a/100000;
    // dy1 = (h/2)*(vf/100000)*sin(60°) — dy1 equals h/2 at the default vf, so the flat edges sit
    // on the top/bottom of the box.
    static List<IReadOnlyList<(double X, double Y)>> Hexagon(double width, double height, Dictionary<string, double> adjustments)
    {
        var shortSide = Math.Min(width, height);
        var adj = Pin(0, Adjustment(adjustments, "adj", 25000), 50000 * width / shortSide);
        var verticalFactor = Adjustment(adjustments, "vf", 115470);

        var inset = shortSide * adj / 100000;
        var halfHeight = height / 2;
        var dy = halfHeight * (verticalFactor / 100000) * Math.Sin(Math.PI / 3);
        dy = Math.Min(dy, halfHeight);
        var top = halfHeight - dy;
        var bottom = halfHeight + dy;

        return Single(
        [
            (0, halfHeight),
            (inset, top),
            (width - inset, top),
            (width, halfHeight),
            (width - inset, bottom),
            (inset, bottom)
        ]);
    }

    // The radius of a round rectangle's corners: adj of its shorter side, at most half of it.
    static double CornerRadius(double width, double height, Dictionary<string, double> adjustments) =>
        Math.Min(width, height) * Pin(0, Adjustment(adjustments, "adj", 16667), 50000) / 100000;

    // Rounded rectangle: convex quarter-circle corners.
    static List<IReadOnlyList<(double X, double Y)>> RoundRect(double width, double height, Dictionary<string, double> adjustments)
    {
        var radius = CornerRadius(width, height, adjustments);
        var contour = new List<(double X, double Y)>();
        // top-left
        AddArc(contour, radius, radius, radius, 180, 90);
        // top-right
        AddArc(contour, width - radius, radius, radius, 270, 90);
        // bottom-right
        AddArc(contour, width - radius, height - radius, radius, 0, 90);
        // bottom-left
        AddArc(contour, radius, height - radius, radius, 90, 90);
        return Single(contour);
    }

    // Plaque: the roundRect's inverse — concave quarter-circle notches centred on the box
    // corners, scooping inward (Word's ticket/label chrome).
    static List<IReadOnlyList<(double X, double Y)>> Plaque(double width, double height, Dictionary<string, double> adjustments)
    {
        var radius = Math.Min(width, height) * Pin(0, Adjustment(adjustments, "adj", 16667), 50000) / 100000;
        var contour = new List<(double X, double Y)>();
        // top-left notch: (0,r) -> (r,0)
        AddArc(contour, 0, 0, radius, 90, -90);
        // top-right notch: (w-r,0) -> (w,r)
        AddArc(contour, width, 0, radius, 180, -90);
        // bottom-right notch: (w,h-r) -> (w-r,h)
        AddArc(contour, width, height, radius, 270, -90);
        // bottom-left notch: (r,h) -> (0,h-r)
        AddArc(contour, 0, height, radius, 0, -90);
        return Single(contour);
    }

    // Octagon: straight 45° corner cuts of length adj (of min-side). The guide is named adj, like the
    // hexagon's; read as adj1 it was never found, and every octagon took the default cut whatever it
    // declared (menus/07's frame declares 11057 and was cut nearly three times too deep).
    static List<IReadOnlyList<(double X, double Y)>> Octagon(double width, double height, Dictionary<string, double> adjustments)
    {
        var cut = Math.Min(width, height) * Pin(0, Adjustment(adjustments, "adj", 29289), 50000) / 100000;
        return Single(
        [
            (cut, 0),
            (width - cut, 0),
            (width, cut),
            (width, height - cut),
            (width - cut, height),
            (cut, height),
            (0, height - cut),
            (0, cut)
        ]);
    }

    // Isosceles triangle on its base, its apex adj/100000 of the way across (half, by default).
    // angled-tri-fold-brochure's cover lays three translucent ones over its photo, with adj 100000:
    // a right angle at the top right.
    static List<IReadOnlyList<(double X, double Y)>> Triangle(double width, double height, Dictionary<string, double> adjustments)
    {
        var apex = width * Pin(0, Adjustment(adjustments, "adj", 50000), 100000) / 100000;
        return Single([(0, height), (apex, 0), (width, height)]);
    }

    // An arrow-headed band: a notch of ss·adj/100000 cut into its left end and the same point on its
    // right (presetShapeDefinitions chevron).
    static List<IReadOnlyList<(double X, double Y)>> Chevron(double width, double height, Dictionary<string, double> adjustments)
    {
        var shortSide = Math.Min(width, height);
        var point = shortSide * Pin(0, Adjustment(adjustments, "adj", 50000), 100000 * width / shortSide) / 100000;
        return Single([(0, 0), (width - point, 0), (width, height / 2), (width - point, height), (0, height), (point, height / 2)]);
    }

    // A pentagon pointing right: a rectangle with a point of ss·adj/100000 on its right end.
    static List<IReadOnlyList<(double X, double Y)>> HomePlate(double width, double height, Dictionary<string, double> adjustments)
    {
        var shortSide = Math.Min(width, height);
        var point = shortSide * Pin(0, Adjustment(adjustments, "adj", 50000), 100000 * width / shortSide) / 100000;
        return Single([(0, 0), (width - point, 0), (width, height / 2), (width - point, height), (0, height)]);
    }

    // An L: a left upright ss·adj2/100000 wide, a foot ss·adj1/100000 tall.
    static List<IReadOnlyList<(double X, double Y)>> Corner(double width, double height, Dictionary<string, double> adjustments)
    {
        var shortSide = Math.Min(width, height);
        var foot = shortSide * Pin(0, Adjustment(adjustments, "adj1", 50000), 100000 * height / shortSide) / 100000;
        var upright = shortSide * Pin(0, Adjustment(adjustments, "adj2", 50000), 100000 * width / shortSide) / 100000;
        return Single([(0, 0), (upright, 0), (upright, height - foot), (width, height - foot), (width, height), (0, height)]);
    }

    // Five-point star, point up. Outer vertices on the (hf, vf)-scaled half-axes, inner vertices
    // at adj/50000 of the outer radii, alternating every 36°.
    static List<IReadOnlyList<(double X, double Y)>> Star5(double width, double height, Dictionary<string, double> adjustments)
    {
        var inner = Pin(0, Adjustment(adjustments, "adj", 19098), 50000) / 50000;
        var outerX = width / 2 * Adjustment(adjustments, "hf", 105146) / 100000;
        var outerY = height / 2 * Adjustment(adjustments, "vf", 110557) / 100000;
        var centerX = width / 2;
        var centerY = height / 2;

        var contour = new List<(double X, double Y)>(10);
        for (var point = 0; point < 5; point++)
        {
            var outerAngle = point * 72 * Math.PI / 180;
            contour.Add((centerX + outerX * Math.Sin(outerAngle), centerY - outerY * Math.Cos(outerAngle)));
            var innerAngle = (point * 72 + 36) * Math.PI / 180;
            contour.Add((centerX + outerX * inner * Math.Sin(innerAngle), centerY - outerY * inner * Math.Cos(innerAngle)));
        }

        return Single(contour);
    }

    // Picture-frame ring: outer box with an inner box inset by adj1 (of min-side). The inner
    // contour winds the opposite way so both non-zero and even-odd fills leave the hole open.
    static List<IReadOnlyList<(double X, double Y)>> Frame(double width, double height, Dictionary<string, double> adjustments)
    {
        var inset = Math.Min(width, height) * Pin(0, Adjustment(adjustments, "adj1", 12500), 50000) / 100000;
        List<(double X, double Y)> outer = [(0, 0), (width, 0), (width, height), (0, height)];
        List<(double X, double Y)> innerReversed =
        [
            (inset, inset),
            (inset, height - inset),
            (width - inset, height - inset),
            (width - inset, inset)
        ];
        return [outer, innerReversed];
    }

    // A ring: the ellipse less one inset by adj (25% of the short side by default), the hole wound the
    // other way as Frame's is.
    static List<IReadOnlyList<(double X, double Y)>> Donut(double width, double height, Dictionary<string, double> adjustments)
    {
        var thickness = Math.Min(width, height) * Pin(0, Adjustment(adjustments, "adj", 25000), 50000) / 100000;
        List<(double X, double Y)> outer = [];
        EllipseArc(outer, width / 2, height / 2, width / 2, height / 2, 0, 360);
        List<(double X, double Y)> inner = [];
        EllipseArc(inner, width / 2, height / 2, width / 2 - thickness, height / 2 - thickness, 360, -360);
        return [outer, inner];
    }

    // A band of a ring from adj1 clockwise to adj2 (angles in 60,000ths of a degree, 180 and 0 by
    // default: the top half), adj3 thick (25% of the short side).
    static List<IReadOnlyList<(double X, double Y)>> BlockArc(double width, double height, Dictionary<string, double> adjustments)
    {
        var start = Adjustment(adjustments, "adj1", 10800000) / 60000;
        var end = Adjustment(adjustments, "adj2", 0) / 60000;
        var sweep = end - start;
        if (sweep < 0)
        {
            sweep += 360;
        }

        var thickness = Math.Min(width, height) * Pin(0, Adjustment(adjustments, "adj3", 25000), 50000) / 100000;
        List<(double X, double Y)> contour = [];
        EllipseArc(contour, width / 2, height / 2, width / 2, height / 2, start, sweep);
        EllipseArc(contour, width / 2, height / 2, width / 2 - thickness, height / 2 - thickness, start + sweep, -sweep);
        return [contour];
    }

    // An elliptical arc, its angles DrawingML's: measured on the ellipse as seen, clockwise from +x.
    static void EllipseArc(List<(double X, double Y)> contour, double centerX, double centerY, double radiusX, double radiusY, double startDegrees, double sweepDegrees)
    {
        var steps = Math.Max(8, (int) Math.Ceiling(Math.Abs(sweepDegrees) / 3));
        for (var step = 0; step <= steps; step++)
        {
            var angle = (startDegrees + sweepDegrees * step / steps) * Math.PI / 180;
            var parametric = Math.Atan2(radiusX * Math.Sin(angle), radiusY * Math.Cos(angle));
            contour.Add((centerX + radiusX * Math.Cos(parametric), centerY + radiusY * Math.Sin(parametric)));
        }
    }

    // Rectangle with the two top corners rounded (adj1) and the two bottom corners rounded
    // (adj2, default square) — Word's tab/card header chrome.
    static List<IReadOnlyList<(double X, double Y)>> Round2SameRect(double width, double height, Dictionary<string, double> adjustments)
    {
        var shortSide = Math.Min(width, height);
        var topRadius = shortSide * Pin(0, Adjustment(adjustments, "adj1", 16667), 50000) / 100000;
        var bottomRadius = shortSide * Pin(0, Adjustment(adjustments, "adj2", 0), 50000) / 100000;

        var contour = new List<(double X, double Y)>();
        if (topRadius > 0)
        {
            AddArc(contour, topRadius, topRadius, topRadius, 180, 90);
            AddArc(contour, width - topRadius, topRadius, topRadius, 270, 90);
        }
        else
        {
            contour.Add((0, 0));
            contour.Add((width, 0));
        }

        if (bottomRadius > 0)
        {
            AddArc(contour, width - bottomRadius, height - bottomRadius, bottomRadius, 0, 90);
            AddArc(contour, bottomRadius, height - bottomRadius, bottomRadius, 90, 90);
        }
        else
        {
            contour.Add((width, height));
            contour.Add((0, height));
        }

        return Single(contour);
    }
}
