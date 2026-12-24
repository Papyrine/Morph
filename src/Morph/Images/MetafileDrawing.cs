/// <summary>
/// What a Windows metafile (EMF or WMF) draws, read into shapes and text in the unit square of the
/// picture's frame: x from its left edge to its right, y from its top to its bottom. A text's size and a
/// line's width are fractions of the frame's height, so the drawing scales with whatever box it is put in.
///
/// It is what <see cref="MetafileReader"/> makes of a legacy OLE object's preview — PowerPoint keeps an
/// MS Graph chart only as such a picture — and is drawn by turning each item into an ordinary floating
/// shape or text box (<c>SlideShapeParser.ParseOle</c>), so no painter needs to know about metafiles.
/// </summary>
sealed record MetafileDrawing(IReadOnlyList<MetafileItem> Items)
{
    /// <summary>
    /// The drawing in stretches of items cut to the same clip, or to none, in the order they are drawn: a
    /// clip is set once for all that follows it.
    /// </summary>
    public IEnumerable<(MetafileClip? Clip, MetafileDrawing Part)> Parts()
    {
        var start = 0;
        for (var index = 1; index <= Items.Count; index++)
        {
            if (index < Items.Count &&
                ReferenceEquals(Items[index].Clip, Items[start].Clip))
            {
                continue;
            }

            yield return (Items[start].Clip, new([.. Items.Skip(start).Take(index - start)]));
            start = index;
        }
    }
}

/// <summary>
/// What an item is cut to, in the unit square of the frame: a box, and the figures inside it where it is not
/// the whole box, none of which lies over another. The items a clip was in force for share the one object.
/// </summary>
sealed record MetafileClip(double Left, double Top, double Right, double Bottom, IReadOnlyList<IReadOnlyList<(double X, double Y)>>? Figures = null);

abstract record MetafileItem
{
    /// <summary>The clip it is drawn under, null when it is drawn whole.</summary>
    public MetafileClip? Clip { get; init; }
}

/// <summary>
/// One or more figures drawn together (a polygon, a polyline, a rectangle, a polypolygon's parts): each
/// figure a list of points, filled when <see cref="FillHex"/> is set (figures closed) and stroked when
/// <see cref="LineHex"/> is. <see cref="EvenOdd"/> fills by the even-odd rule, which leaves the hole of a
/// ring open whichever way its two outlines run, and not by the nonzero one.
/// </summary>
sealed record MetafilePath(IReadOnlyList<IReadOnlyList<(double X, double Y)>> Figures, bool Closed, string? FillHex, string? LineHex, double LineWidth, bool EvenOdd = false) : MetafileItem;

/// <summary>
/// A run of text drawn at a reference point, aligned to it as <c>SetTextAlign</c> said: horizontally
/// left, centre or right, vertically top, baseline or bottom. <see cref="Degrees"/> turns it
/// anticlockwise about the point (the font's escapement).
/// </summary>
sealed record MetafileText(
    string Text,
    double X,
    double Y,
    string FontFamily,
    double Size,
    bool Bold,
    bool Italic,
    bool Underline,
    string ColorHex,
    MetafileTextAlign Horizontal,
    MetafileTextBaseline Vertical,
    double Degrees) : MetafileItem;

enum MetafileTextAlign
{
    Left,
    Centre,
    Right
}

enum MetafileTextBaseline
{
    Top,
    Baseline,
    Bottom
}
