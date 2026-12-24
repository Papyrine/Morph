/// <summary>Where an axis's tick labels stand (<c>c:tickLblPos</c>).</summary>
enum ChartLabelPlace
{
    /// <summary>Beside the axis, wherever it crosses the other (<c>nextTo</c>).</summary>
    Beside,

    /// <summary>Outside the plot, at the end where the other axis is least.</summary>
    Low,

    /// <summary>Outside the plot, at the end where the other axis is greatest.</summary>
    High
}
