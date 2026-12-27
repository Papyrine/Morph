/// <summary>
/// The box a 3-D chart stands in: its proportions, which of its sides are drawn, and where its axes are. Read off the
/// tick marks in PowerPoint 16's PDFs of 180 charts (2026-12-25).
///
/// For every 1 it is across, a chart with a series to a row is a category deep to each row, by <c>c:depthPercent</c>,
/// and one of a single row as deep as its bars with the gap round them, or a category. How high it is
/// <c>c:hPercent</c> says, or the plot's own proportions where that is not there. With a series to a row it is only
/// so many categories' share of that: half of the rows and categories together, rounded down.
/// </summary>
sealed class ChartStage
{
    readonly int rows;

    // Where along a row's depth its bars, its slab or its ribbon stand, the gap round them left out
    readonly double thickness;

    /// <summary>
    /// The one fitted into <paramref name="box"/>, whose proportions it has unless it is given
    /// <paramref name="proportions"/>, or the file says how high it is.
    /// </summary>
    public ChartStage(ChartModel chart, ChartView3D view, int categoryCount, int rows, float points, (float X, float Y, float Width, float Height) box, double? proportions = null)
    {
        this.rows = rows;
        Horizontal = chart is {Kind: ChartKind.Bar, Horizontal: true};
        var gapDepth = view.GapDepthPercent / 100;
        thickness = 1 / (1 + gapDepth);
        var beside = view.SeriesInRows || chart.Grouping != ChartGrouping.Clustered ? 1 : chart.Series.Count;
        BarWidth = 1 / (beside + chart.GapWidthPercent / 100);
        Height = view.HeightPercent / 100 ?? proportions ?? box.Height / box.Width;
        if (view.SeriesInRows)
        {
            var spanned = chart.PointsOnTicks ? categoryCount - 1 : categoryCount;
            Height *= Math.Max(1, (rows + spanned) / 2) / (double) categoryCount;
            Depth = rows / (double) categoryCount;
        }
        else
        {
            Depth = (chart.Kind == ChartKind.Bar ? BarWidth * (1 + gapDepth) : 1) / categoryCount * (Horizontal ? Height : 1);
        }

        Depth *= view.DepthPercent / 100;
        Camera = ChartCamera.Of(view, Height, Depth, points, box);
        Light = chart.Kind == ChartKind.Surface ? ChartLight.OnSurface(Camera) : ChartLight.OnBoxes(view, Camera);

        var turn = (view.RotateY % 360 + 360) % 360;
        var near = turn is < 90 or >= 270 ? 0 : 1;
        RightAngled = view.RightAngleAxes;
        Turned = turn >= 180;
        AcrossBack = RightAngled ? 0 : near;
        UprightBack = RightAngled
            ? Turned ? 1 : 0
            : turn is < 90 or >= 180 and < 270 ? 0 : 1;
        WallBack = RightAngled ? 1 : 1 - near;
        FromAbove = view.RotateX >= 0;
    }

    public ChartCamera Camera { get; }

    public ChartLight Light { get; }

    /// <summary>How high it is, and how deep, for every 1 across.</summary>
    public double Height { get; }

    public double Depth { get; }

    /// <summary>Its categories run up it, and its values across.</summary>
    public bool Horizontal { get; }

    public bool RightAngled { get; }

    /// <summary>A bar's width, as a part of its category's.</summary>
    public double BarWidth { get; }

    /// <summary>The viewer sees its left side and not its right: its side wall is on the right, and its depth axis on the left.</summary>
    public bool Turned { get; }

    /// <summary>The floor is seen, and the axes along it.</summary>
    public bool FromAbove { get; }

    /// <summary>How far back the axis along its foot is: 0 at the front and 1 at the back.</summary>
    public double AcrossBack { get; }

    /// <summary>How far back the axis up it is, which is always on its left side.</summary>
    public double UprightBack { get; }

    /// <summary>How far back the wall behind it is.</summary>
    public double WallBack { get; }

    /// <summary>A place in the chart's own space, in parts of its width, height and depth.</summary>
    public Vector3 Space(double across, double up, double back) =>
        new((float) (across - 0.5), (float) ((up - 0.5) * Height), (float) ((back - 0.5) * Depth));

    /// <summary>A place so far along its categories, up its values and back.</summary>
    public Vector3 Place(double along, double value, double back) =>
        Horizontal ? Space(value, along, back) : Space(along, value, back);

    /// <summary>The same on the page.</summary>
    public (float X, float Y) At(double along, double value, double back) =>
        Camera.At(Place(along, value, back));

    /// <summary>How far back what a row holds starts and ends.</summary>
    public (double Front, double Back) Row(int row) =>
        ((row + (1 - thickness) / 2) / rows, (row + (1 + thickness) / 2) / rows);

    /// <summary>How far something is from the viewer along one of the chart's own ways, from one end of it to the other.</summary>
    public static double Gap(float from, float to, float eye) =>
        Math.Max(0, Math.Max(Math.Min(from, to) - eye, eye - Math.Max(from, to)));
}
