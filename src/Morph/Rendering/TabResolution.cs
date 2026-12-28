/// <summary>
/// Where a tab goes (<see cref="TabStopResolver.Resolve"/>): its destination in points from the margin, the
/// stop it went to (null for a default stop, or where it collapses), and whether the text after it runs over
/// (<c>TabStopResolver.RunsOver</c>). <see cref="ReachesMargin"/> says whether the stop lets the line run on
/// past the right indent to the margin (<c>TabStopResolver.ReachesMargin</c>). <see cref="StandsAt"/> is what
/// the text is set against: how it stands there, and where that is.
/// </summary>
readonly record struct TabResolution(double DestinationX, TabStop? Stop, bool RunsOver)
{
    public bool ReachesMargin { get; init; }

    public (TabAlignment Alignment, double Position) StandsAt { get; init; } = (TabAlignment.Left, DestinationX);
}
