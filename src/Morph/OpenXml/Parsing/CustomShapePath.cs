using A = OfficeOpenXml.Drawing;

/// <summary>
/// One <c>a:path</c> of a shape's own geometry, worked out for a shape of a size: its contours, in the unit
/// square of the shape's box.
/// </summary>
sealed class CustomShapePath
{
    // The longest chord a curve keeps. On a 360pt-radius arc a 4pt chord strays 0.006pt from the curve, far
    // under a pixel at any DPI the converters render.
    const double chordPoints = 4;

    // Whatever its size: twelve chords to a quarter circle are invisible on an icon
    const int fewestChords = 12;
    const int mostChords = 128;

    // Past any page. A line that runs on farther would take a dashed stroke an age to draw.
    const double farthestPoints = 100_000;

    readonly ShapeGuides guides;
    readonly double widthPoints;
    readonly double heightPoints;
    readonly double gridWidth;
    readonly double gridHeight;
    readonly List<IReadOnlyList<(double X, double Y)>> contours = [];
    readonly List<IReadOnlyList<(double X, double Y)>> closed = [];
    readonly List<IReadOnlyList<(double X, double Y)>> open = [];
    List<(double X, double Y)>? contour;

    public CustomShapePath(A.Path path, ShapeGuides guides, double widthPoints, double heightPoints)
    {
        this.guides = guides;
        this.widthPoints = widthPoints;
        this.heightPoints = heightPoints;

        // A path without a width or a height of its own is in the shape's, each by itself
        gridWidth = path.Width is {HasValue: true, Value: > 0} width ? width.Value : widthPoints * OoxmlUnits.EmusPerPoint;
        gridHeight = path.Height is {HasValue: true, Value: > 0} height ? height.Value : heightPoints * OoxmlUnits.EmusPerPoint;

        var fill = path.Fill?.Value ?? A.PathFillModeValues.Norm;
        Filled = fill != A.PathFillModeValues.None;
        Stroked = path.Stroke?.Value ?? true;
        LineCentred = path.ExtrusionOk?.Value == false;
        if (fill == A.PathFillModeValues.Lighten)
        {
            Shade = ShapeLayer.More;
        }
        else if (fill == A.PathFillModeValues.LightenLess)
        {
            Shade = ShapeLayer.Less;
        }
        else if (fill == A.PathFillModeValues.Darken)
        {
            Shade = -ShapeLayer.More;
        }
        else if (fill == A.PathFillModeValues.DarkenLess)
        {
            Shade = -ShapeLayer.Less;
        }

        foreach (var command in path.ChildElements)
        {
            Read(command);
        }

        Finish(open);
    }

    /// <summary>Whether the shape's fill paints the path.</summary>
    public bool Filled { get; }

    /// <summary>Whether the shape's line runs along the path.</summary>
    public bool Stroked { get; }

    /// <inheritdoc cref="ShapeLayer.LineCentred"/>
    public bool LineCentred { get; }

    /// <summary>How far the fill is taken towards white, or below zero towards black.</summary>
    public double Shade { get; }

    /// <summary>
    /// Whether the path draws from where it has no point to draw from: before any <c>a:moveTo</c>, or after an
    /// <c>a:close</c>. Office opens the file and shows nothing of the shape, its other paths included.
    /// </summary>
    public bool IsBroken { get; private set; }

    /// <summary>The contours that end in an <c>a:close</c>.</summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>> Closed => closed;

    /// <summary>The contours a stroke leaves open.</summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>> Open => open;

    /// <summary>
    /// The contours: each <c>a:moveTo</c> begins one, so that holes and pieces that stand apart are not joined
    /// by a line between them. None of fewer than two points, which draw nothing.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>> Contours => contours;

    void Read(OpenXmlElement command)
    {
        switch (command)
        {
            case A.MoveTo move:
                Finish(open);
                if (TryRead(move.Point, out var begin))
                {
                    contour = [begin];
                }

                break;
            case A.LineTo line:
                if (TryRead(line.Point, out var end) &&
                    HasBegun(out var drawn))
                {
                    drawn.Add(end);
                }

                break;
            case A.CubicBezierCurveTo or A.QuadraticBezierCurveTo:
                Curve(command);
                break;
            case A.ArcTo arc:
                Arc(arc);
                break;
            case A.CloseShapePath:
                Finish(closed);
                break;
        }
    }

    bool HasBegun([NotNullWhen(true)] out List<(double X, double Y)>? begun)
    {
        begun = contour;
        IsBroken |= contour == null;
        return contour != null;
    }

    void Curve(OpenXmlElement curve)
    {
        var points = new List<(double X, double Y)>(3);
        foreach (var point in curve.Elements<A.Point>())
        {
            if (!TryRead(point, out var read))
            {
                return;
            }

            points.Add(read);
        }

        if (points.Count != (curve is A.CubicBezierCurveTo ? 3 : 2) ||
            !HasBegun(out var drawn))
        {
            return;
        }

        // The lines between a curve's handles are never shorter than the curve, which bounds its chords
        var length = 0d;
        var previous = drawn[^1];
        foreach (var point in points)
        {
            var across = (point.X - previous.X) / gridWidth * widthPoints;
            var down = (point.Y - previous.Y) / gridHeight * heightPoints;
            length += Math.Sqrt(across * across + down * down);
            previous = point;
        }

        ShapeCurves.AddCurve(drawn, CollectionsMarshal.AsSpan(points), Chords(length));
    }

    void Arc(A.ArcTo arc)
    {
        if (!guides.TryRead(arc.WidthRadius?.Value, out var radiusX) ||
            !guides.TryRead(arc.HeightRadius?.Value, out var radiusY) ||
            !guides.TryRead(arc.StartAngle?.Value, out var start) ||
            !guides.TryRead(arc.SwingAngle?.Value, out var swing) ||
            !HasBegun(out var drawn))
        {
            return;
        }

        // Once round is as far as Office goes: 450 and 720 degrees draw a whole ellipse and end where they began
        const double unitsPerDegree = 60000;
        var sweep = Math.Clamp(swing / unitsPerDegree, -360, 360);
        var radius = Math.Max(Math.Abs(radiusX) / gridWidth * widthPoints, Math.Abs(radiusY) / gridHeight * heightPoints);
        var chordsPerQuarter = Chords(radius * Math.PI / 2);
        ShapeCurves.AddArc(drawn, radiusX, radiusY, start / unitsPerDegree, sweep, 90.0 / chordsPerQuarter, fewestChords: 1);
    }

    static int Chords(double lengthPoints) =>
        lengthPoints < chordPoints * mostChords
            ? Math.Max(fewestChords, (int) Math.Ceiling(lengthPoints / chordPoints))
            : mostChords;

    // Banks the contour in hand, scaled from the path's own grid into the unit square
    void Finish(List<IReadOnlyList<(double X, double Y)>> kind)
    {
        if (contour is {Count: > 1})
        {
            IReadOnlyList<(double X, double Y)> finished = [.. contour.Select(_ => (Unit(_.X, gridWidth, widthPoints), Unit(_.Y, gridHeight, heightPoints)))];
            contours.Add(finished);
            kind.Add(finished);
        }

        contour = null;
    }

    static double Unit(double value, double grid, double points)
    {
        if (grid <= 0)
        {
            return 0;
        }

        var farthest = farthestPoints / Math.Max(points, 1);
        return Math.Clamp(value / grid, -farthest, farthest);
    }

    bool TryRead([NotNullWhen(true)] A.Point? point, out (double X, double Y) read)
    {
        read = default;
        if (point == null ||
            !guides.TryRead(point.X?.Value, out var x) ||
            !guides.TryRead(point.Y?.Value, out var y))
        {
            return false;
        }

        read = (x, y);
        return true;
    }
}
