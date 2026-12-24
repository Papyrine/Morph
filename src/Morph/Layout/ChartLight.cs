using System.Numerics;

/// <summary>
/// The light on a 3-D chart, as it shades a face in its series' colour: 0.39 of the colour wherever it falls, up to
/// 0.75 more the straighter it falls, and a little white where the face mirrors it to the viewer. PowerPoint 16
/// lights boxes from the front of the chart, whichever way it is turned, and surfaces and pies from over the
/// viewer's shoulder, the right one and the left. Read off the pixels of its pictures (2026-12-25): of bars, slabs,
/// ribbons and walls at 96 turns within 3 levels of 255, of 500 slopes of surfaces within 1, and of pies tilted by 5
/// to 90 degrees within 2.
/// </summary>
readonly record struct ChartLight(Vector3 From, Vector3 Viewer)
{
    const double everywhere = 0.39;
    const double straight = 0.75;
    const double mirrored = 57.4;
    const double tightness = 8.4;

    public static ChartLight OnBoxes(ChartView3D view, ChartCamera camera)
    {
        // It comes from the front the viewer sees, but for a chart at right angles always from the same one
        var turn = (view.RotateY % 360 + 360) % 360;
        var right = view.RightAngleAxes || turn <= 180 ? 1 : -1;
        var near = view.RightAngleAxes || turn is <= 90 or >= 270 ? -1 : 1;
        return new(Vector3.Normalize(new(right / 3f, 0.5f, 0.8f * near)), camera.Viewer);
    }

    public static ChartLight OnSurface(ChartCamera camera) =>
        new(camera.Unturned(Vector3.Normalize(new(1, 1, -1))), camera.Viewer);

    public static ChartLight OnPie(ChartCamera camera) =>
        new(camera.Unturned(Vector3.Normalize(new(-1, 1, -1))), camera.Viewer);

    /// <summary>A colour on a face whose front is turned so.</summary>
    public string Lit(string color, Vector3 front)
    {
        var falls = Vector3.Dot(front, From);
        var white = falls > 0
            ? mirrored * Math.Pow(Math.Max(0, Vector3.Dot(2 * falls * front - From, Viewer)), tightness)
            : 0;
        var share = everywhere + straight * Math.Max(0, falls);
        var value = Convert.ToInt32(color, 16);

        int Channel(int shift) =>
            (int) Math.Clamp(Math.Round((value >> shift & 0xFF) * share + white), 0, 255);

        return $"{Channel(16):X2}{Channel(8):X2}{Channel(0):X2}";
    }
}
