/// <summary>
/// Where a tab goes (<see cref="TabStopResolver.Resolve"/>): its destination in points from the margin, the
/// stop it went to (null for a default stop, or where it collapses), and whether the text after it runs over
/// (<c>TabStopResolver.RunsOver</c>). <see cref="ReachesMargin"/> says whether the stop lets the line run on
/// past the right indent to the margin (<c>TabStopResolver.ReachesMargin</c>).
/// </summary>
readonly record struct TabResolution(double DestinationX, TabStop? Stop, bool RunsOver)
{
    public bool ReachesMargin { get; init; }
}
