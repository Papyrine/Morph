/// <summary>
/// The lines an element draws round its paragraphs, and the padding between each and the text: Word's paragraph
/// border and its <c>w:space</c>, in whole points as Word stores them. Padding where there is no line is none of
/// Word's: a padded <c>&lt;p&gt;</c> or <c>&lt;div&gt;</c> without a border is a plain band.
/// </summary>
sealed record HtmlBox
{
    // The most Word holds a paragraph's border off its text by.
    const double maxSpacePoints = 31;

    public required CellBorders Borders { get; init; }

    public double TopSpacePoints { get; init; }

    public double RightSpacePoints { get; init; }

    public double BottomSpacePoints { get; init; }

    public double LeftSpacePoints { get; init; }

    /// <summary>The box a style draws, null when it draws no line.</summary>
    public static HtmlBox? Of(HtmlStyle style)
    {
        if (style.Borders() is not {HasAnyBorder: true} borders)
        {
            return null;
        }

        return new()
        {
            Borders = borders with
            {
                Declared = BorderSides.All
            },
            TopSpacePoints = Space(borders.Top, HtmlSide.Top),
            RightSpacePoints = Space(borders.Right, HtmlSide.Right),
            BottomSpacePoints = Space(borders.Bottom, HtmlSide.Bottom),
            LeftSpacePoints = Space(borders.Left, HtmlSide.Left)
        };

        double Space(BorderEdge edge, HtmlSide side) =>
            edge.IsVisible ? Math.Clamp(Math.Round(style.Padding(side) ?? 0), 0, maxSpacePoints) : 0;
    }

    /// <summary>A paragraph in this box.</summary>
    public ParagraphProperties Round(ParagraphProperties paragraph) =>
        paragraph with
        {
            Borders = Borders,
            BorderTopSpacePoints = TopSpacePoints,
            BorderBottomSpacePoints = BottomSpacePoints,
            BorderLeftSpacePoints = LeftSpacePoints,
            BorderRightSpacePoints = RightSpacePoints
        };
}
