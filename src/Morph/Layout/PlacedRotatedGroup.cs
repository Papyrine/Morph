/// <summary>
/// A run of placed items laid out in an UNROTATED box (<see cref="PlacedItem.X"/>, <see cref="PlacedItem.Y"/>,
/// <see cref="PlacedItem.Width"/>, <see cref="PlacedItem.Height"/> — the box the items were placed in) that a
/// painter draws rotated by <see cref="RotationDegrees"/> about that box's centre. A table cell with
/// <c>w:textDirection</c> lays its content out in a box of the cell's height by its width, centred on the
/// cell, and rotates it into place (−90 for <c>btLr</c>, reading bottom to top; +90 for <c>tbRl</c>); a
/// floating text box with an <c>a:xfrm</c> rotation lays out in its own box and rotates with its chrome
/// (labels/06's "ADMIT ONE" stubs, set across their ticket seams). A metafile's picture is one too, and may be
/// mirrored, its letters with it: over the box's middle, before it is turned.
/// </summary>
sealed record PlacedRotatedGroup(
    float X,
    float Y,
    float Width,
    float Height,
    IReadOnlyList<PlacedItem> Items,
    double RotationDegrees) : PlacedItem(X, Y, Width, Height)
{
    public bool FlipHorizontal { get; init; }

    public bool FlipVertical { get; init; }

    public bool IsMirrored => FlipHorizontal || FlipVertical;
}
