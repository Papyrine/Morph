using System.Numerics;

/// <summary>
/// Where the points of a 3-D chart stand on the page. The chart stands about the middle of a space of its own: x
/// to the right, y up and z away from its front, in parts of how far it is across.
///
/// One that stands in perspective is turned about its upright (<c>c:rotY</c>) and tilted towards the viewer
/// (<c>c:rotX</c>), and seen from as far off as it takes for its corners to fill the box, less 2.8% of that. From
/// there the box's height takes up half of <c>c:perspective</c>, which is twice the angle PowerPoint's dialog says.
/// One whose axes stay at right angles has an upright front, and its depth goes the sine of the one angle across
/// and the sine of the other up. Read off the tick marks in PowerPoint 16's PDFs of 180 charts (2026-12-25), of
/// every turn, tilts from -60 to 90, angles from 0 to 240 and boxes 200 to 460pt high: within 0.4pt.
/// </summary>
sealed class ChartCamera
{
    // How much further off it stands than its corners need
    const double back = 1.0283;

    // What a chart at right angles keeps clear round it, in points: at its sides, its top and foot, its front and its back
    const double aside = 2.1;
    const double above = 2;
    const double before = 2;
    const double behind = 3.9;

    // Far enough for one that looks from nowhere in particular
    const float away = 10000;

    // The page's place of a point is its place in the turned space, less this, by the scale, over how far off it is
    readonly bool perspective;
    readonly double distance;
    readonly double scale;
    readonly (double X, double Y) middle;
    readonly (double X, double Y) page;

    // What a unit of depth moves a point of a chart at right angles, and where its front is
    readonly (double X, double Y)? slant;
    readonly double front;

    readonly (double Sin, double Cos) turn;
    readonly (double Sin, double Cos) tilt;

    /// <summary>Where it is seen from, in the chart's own space.</summary>
    public Vector3 Eye { get; }

    /// <summary>Towards the viewer from the middle of the page, in the chart's own space.</summary>
    public Vector3 Viewer { get; }

    // In perspective, and without any where the angle is under half a degree
    ChartCamera(IReadOnlyList<Vector3> corners, double tilted, double turned, double angle, (float X, float Y, float Width, float Height) box)
    {
        turn = Math.SinCos(turned * Math.PI / 180);
        tilt = Math.SinCos(tilted * Math.PI / 180);
        page = (box.X + box.Width / 2, box.Y + box.Height / 2);
        perspective = angle >= 1;
        Viewer = Unturned(new(0, 0, -1));
        var spread = perspective ? Math.Tan(Math.Min(angle, 240) / 4 * Math.PI / 180) : 0;
        var (across, x) = Reach(_ => _.X, spread * box.Width / box.Height);
        var (up, y) = Reach(_ => _.Y, spread);
        middle = (x, y);
        if (perspective)
        {
            distance = Math.Max(across, up) * back;
            scale = box.Height / 2 / spread;
            Eye = Unturned(new((float) x, (float) y, (float) -distance));
            return;
        }

        distance = 1;
        scale = Math.Min(box.Width / across, box.Height / up) / back;
        Eye = Viewer * away;

        // How far off the corners are all inside the angle, along one way of the page, and the middle they are
        // seen from there. Without one it is how far they reach.
        (double Distance, double Middle) Reach(Func<Vector3, double> way, double wide)
        {
            var most = double.MinValue;
            var least = double.MaxValue;
            foreach (var corner in corners)
            {
                var at = Turned(corner);
                most = Math.Max(most, way(at) - wide * at.Z);
                least = Math.Min(least, way(at) + wide * at.Z);
            }

            return (Math.Max(most - least, 1e-6) / (wide > 0 ? 2 * wide : 1), (most + least) / 2);
        }
    }

    // At right angles
    ChartCamera(double height, double depth, double tilted, double turned, float points, (float X, float Y, float Width, float Height) box)
    {
        // Past a quarter turn it is lit as if it were turned back
        var round = (turned % 360 + 360) % 360;
        turn = Math.SinCos((round <= 90 ? round : round <= 270 ? 180 - round : round - 360) * Math.PI / 180);
        tilt = Math.SinCos(tilted * Math.PI / 180);
        Viewer = Unturned(new(0, 0, -1));
        var (across, up) = (Math.Sin(turned * Math.PI / 180), Math.Sin(tilted * Math.PI / 180));
        slant = (across, up);
        Eye = new Vector3((float) across, (float) up, -1) * away;

        // A point, for every 1 the chart is across
        var unit = points / box.Width;
        var deep = depth + (before + behind) * unit;
        var wide = 1 + 2 * aside * unit + deep * Math.Abs(across);
        var high = height + 2 * above * unit + deep * Math.Abs(up);
        scale = Math.Min(box.Width / wide, box.Height / high);

        // The page's place of the front's middle
        var left = box.X + (box.Width - scale * wide) / 2 + scale * aside * unit + scale * deep * Math.Max(0, -across);
        var foot = box.Y + box.Height - (box.Height - scale * high) / 2 - scale * above * unit - scale * deep * Math.Max(0, -up);
        page = (left + scale / 2, foot - scale * height / 2);
        front = -depth / 2;
    }

    /// <summary>
    /// One that has a box so high and so deep, for every 1 it is across, in all of a box on the page, a point of the
    /// chart being so many of the page's.
    /// </summary>
    public static ChartCamera Of(ChartView3D view, double height, double depth, float points, (float X, float Y, float Width, float Height) box)
    {
        if (view.RightAngleAxes)
        {
            return new(height, depth, view.RotateX, view.RotateY, points, box);
        }

        var corners = new List<Vector3>();
        for (var corner = 0; corner < 8; corner++)
        {
            corners.Add(new((corner & 1) - 0.5f, ((corner >> 1 & 1) - 0.5f) * (float) height, ((corner >> 2) - 0.5f) * (float) depth));
        }

        return new(corners, view.RotateX, view.RotateY, view.Perspective, box);
    }

    /// <summary>One that has all of a disc: so far from its middle to its rim, and so thick.</summary>
    public static ChartCamera Of(ChartView3D view, double radius, float thickness, (float X, float Y, float Width, float Height) box)
    {
        const int sides = 180;
        var rims = new List<Vector3>();
        for (var side = 0; side < sides; side++)
        {
            var (across, deep) = Math.SinCos(side * 2 * Math.PI / sides);
            rims.Add(new((float) (radius * across), thickness / 2, (float) (radius * deep)));
            rims.Add(new((float) (radius * across), -thickness / 2, (float) (radius * deep)));
        }

        return new(rims, view.RotateX, 0, view.Perspective, box);
    }

    /// <summary>The page's place of a point.</summary>
    public (float X, float Y) At(Vector3 point)
    {
        if (slant is { } move)
        {
            var deep = point.Z - front;
            return ((float) (page.X + scale * (point.X + deep * move.X)), (float) (page.Y - scale * (point.Y + deep * move.Y)));
        }

        var at = Turned(point);

        // Nothing it was fitted to is behind the viewer, and nothing else is let get there
        var size = perspective ? scale / Math.Max(distance + at.Z, distance / 1000) : scale;
        return ((float) (page.X + size * (at.X - middle.X)), (float) (page.Y - size * (at.Y - middle.Y)));
    }

    /// <summary>
    /// The point so high up that has a place on the page, of a chart that is not at right angles. Null where the
    /// viewer sees that height edge on, or not at all there.
    /// </summary>
    public Vector3? At(float x, float y, float height)
    {
        var (aside, up) = ((x - page.X) / scale, (page.Y - y) / scale);
        var from = perspective ? Eye : Unturned(new((float) (middle.X + aside), (float) (middle.Y + up), 0));
        var way = perspective ? Unturned(new((float) aside, (float) up, 1)) : Unturned(new(0, 0, 1));
        if (Math.Abs(way.Y) < 1e-4)
        {
            return null;
        }

        var far = (height - from.Y) / way.Y;
        return perspective && far <= 0 ? null : from + far * way;
    }

    /// <summary>Whether a face through a point, its front so turned, has that front to the viewer.</summary>
    public bool Sees(Vector3 front, Vector3 point) =>
        Vector3.Dot(front, Eye - point) > 0;

    // A point of the chart's own space as it is turned and tilted, towards the page and away from the viewer
    Vector3 Turned(Vector3 point)
    {
        var x = turn.Cos * point.X + turn.Sin * point.Z;
        var z = turn.Cos * point.Z - turn.Sin * point.X;
        return new((float) x, (float) (tilt.Cos * point.Y + tilt.Sin * z), (float) (tilt.Cos * z - tilt.Sin * point.Y));
    }

    /// <summary>A direction of the page's, z away from the viewer, in the chart's own space.</summary>
    public Vector3 Unturned(Vector3 point)
    {
        var y = tilt.Cos * point.Y - tilt.Sin * point.Z;
        var z = tilt.Sin * point.Y + tilt.Cos * point.Z;
        return new((float) (turn.Cos * point.X - turn.Sin * z), (float) y, (float) (turn.Sin * point.X + turn.Cos * z));
    }
}
