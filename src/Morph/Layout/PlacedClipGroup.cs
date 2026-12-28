/// <summary>
/// Placed items drawn only where they fall inside the group's box, which is in points from the page's
/// top-left like every other <see cref="PlacedItem"/>. The items keep their own absolute positions and
/// may reach outside the box; a painter clips to it, draws them and lifts the clip.
///
/// <para>This is how a spreadsheet's drawings follow its grid across pages: a picture standing over
/// rows that a page break parts is printed by Excel in two pieces, the top on one page and the rest on
/// the next, each cut at the rows its page holds (see <c>Fragmenter.HangSheetFloats</c>). It is
/// also how a Word text box of fixed size cuts off the text that it has no room for
/// (<c>Fragmenter.CutTo</c>), and how a paragraph or a cell cuts the pictures in its lines
/// (<c>Fragmenter.CutPictures</c>).</para>
///
/// <para>A metafile clips to other shapes than a box (<see cref="MetafileRegion"/>), and its picture may be cut
/// to one, which are its <see cref="Figures"/>.</para>
/// </summary>
sealed record PlacedClipGroup(
    float X,
    float Y,
    float Width,
    float Height,
    IReadOnlyList<PlacedItem> Items) : PlacedItem(X, Y, Width, Height)
{
    /// <summary>
    /// The figures the items are clipped to, in points from the box's top left corner and all inside the box;
    /// null when they are clipped to the box. Where one lies over another, a point is inside unless they run
    /// round it in opposite directions, as in a shape's outline.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Figures { get; init; }

    /// <summary>
    /// Whether what is cut is a picture, which stands where the layout puts it on a page that is stretched
    /// (<see cref="PageStretch"/>), and the box with it. The box that cuts text is stretched as the text is.
    /// </summary>
    public bool CutsPicture { get; init; }

    /// <summary>What a painter scales the box by, about the page's corner, on a page stretched so.</summary>
    public (float X, float Y) Scale((float X, float Y) stretch) =>
        CutsPicture ? PageStretch.Unstretched(stretch) : (1, 1);
}
