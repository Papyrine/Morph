/// <summary>
/// What a text frame (<c>w:framePr</c>) is placed against: the column its text is set in, the top and
/// bottom margins of the page's body, and the page, whose number says which side is the inside. Every rule
/// here was read off Word's own XPS (Word 16, 2026-12-25: a Letter page with 1in margins, a frame of
/// 100pt and one as wide as its text, each anchor with each offset and alignment).
/// </summary>
readonly record struct FrameArea(PageSettings Page, float ColumnLeft, float ColumnWidth, float MarginTop, float MarginBottom, bool IsOddPage)
{
    /// <summary>
    /// The left of a frame. In the column or between the margins it stands at its offset, or aligned within
    /// them. Against the page it stands at its offset or in the middle, but its left is the left margin's:
    /// it ends its distance from the text (<c>w:hSpace</c>) short of the margin, and the right begins as
    /// far past the right one, each no further than the paper's edge (margins of 144pt and 50pt: 50pt wide
    /// at 94 and 562, 84 and 562 with a distance of 10pt, and 200pt wide at 0).
    /// </summary>
    public float Left(ParagraphFrame frame, float width)
    {
        var alignment = frame.HorizontalAlignment switch
        {
            FrameHorizontalAlignment.Inside => IsOddPage ? FrameHorizontalAlignment.Left : FrameHorizontalAlignment.Right,
            FrameHorizontalAlignment.Outside => IsOddPage ? FrameHorizontalAlignment.Right : FrameHorizontalAlignment.Left,
            var other => other
        };
        var pageWidth = (float) Page.WidthPoints;
        var marginLeft = (float) Page.MarginLeft;
        var marginRight = pageWidth - (float) Page.MarginRight;

        if (frame.HorizontalAnchor == HorizontalAnchor.Page)
        {
            var space = (float) frame.HorizontalSpacePoints;
            return alignment switch
            {
                FrameHorizontalAlignment.Left => Math.Max(0, marginLeft - space - width),
                FrameHorizontalAlignment.Center => (pageWidth - width) / 2,
                FrameHorizontalAlignment.Right => Math.Min(marginRight + space, pageWidth - width),
                _ => (float) frame.XPoints
            };
        }

        var (left, right) = frame.HorizontalAnchor == HorizontalAnchor.Margin
            ? (marginLeft, marginRight)
            : (ColumnLeft, ColumnLeft + ColumnWidth);
        return alignment switch
        {
            FrameHorizontalAlignment.Left => left,
            FrameHorizontalAlignment.Center => (left + right - width) / 2,
            FrameHorizontalAlignment.Right => right - width,
            _ => left + (float) frame.XPoints
        };
    }

    /// <summary>
    /// The top of a frame. Against the text it stands its offset under <paramref name="textTop"/>, where the
    /// paragraph after it begins, before that paragraph's own spacing; an alignment moves it nowhere. Against
    /// the margins or the page it stands at its offset or aligned within them, the inside being the top and
    /// the outside the bottom, and the page's being half the header's and the footer's distance from
    /// its edges. It is kept on the paper: a footer's five-line frame anchored to its text ended at the
    /// paper's foot.
    /// </summary>
    public float Top(ParagraphFrame frame, float height, float textTop)
    {
        var pageHeight = (float) Page.HeightPoints;
        var offset = (float) frame.YPoints;
        var top = (frame.VerticalAnchor, frame.VerticalAlignment) switch
        {
            (VerticalAnchor.Page, FrameVerticalAlignment.Center) => (pageHeight - height) / 2,
            (VerticalAnchor.Page, FrameVerticalAlignment.Bottom) => pageHeight - height,
            (VerticalAnchor.Page, FrameVerticalAlignment.Inside) => (float) Page.HeaderDistance / 2,
            (VerticalAnchor.Page, FrameVerticalAlignment.Outside) => pageHeight - (float) Page.FooterDistance / 2 - height,
            (VerticalAnchor.Page, _) => offset,
            (VerticalAnchor.Margin, FrameVerticalAlignment.Center) => (MarginTop + MarginBottom - height) / 2,
            (VerticalAnchor.Margin, FrameVerticalAlignment.Bottom or FrameVerticalAlignment.Outside) => MarginBottom - height,
            (VerticalAnchor.Margin, _) => MarginTop + offset,
            _ => textTop + offset
        };
        return Math.Max(0, Math.Min(top, pageHeight - height));
    }
}
