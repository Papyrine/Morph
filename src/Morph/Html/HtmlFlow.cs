/// <summary>
/// What the content of an element is read in: the look of its text, the paragraph a line of that text makes, and
/// what the elements around it say of both.
/// </summary>
sealed record HtmlFlow
{
    /// <summary>The look of text that stands here.</summary>
    public required RunProperties Text { get; init; }

    /// <summary>
    /// The size HTML has text at here, which one in <c>em</c>s or in percent is of. It is not that of
    /// <see cref="Text"/> until something sizes it: text that nothing does Word sets at the size of the document's
    /// Normal where it is loose, and takes to be HTML's 12pt whatever that is.
    /// </summary>
    public double FontSize { get; init; } = HtmlTextDefaults.FontSizePoints;

    /// <summary>How much of its size text here is drawn at, less than all of it above or below the line.</summary>
    public double Scale { get; init; } = 1;

    /// <summary>
    /// The look a <c>&lt;p&gt;</c> or a heading that stands here starts from. Word sets those in the browser's
    /// serif and loose text in the document's Normal, and what the elements around them say is over both.
    /// </summary>
    public required RunProperties Block { get; init; }

    /// <summary>
    /// The paragraph a line of text here makes, but for its spacing (<see cref="Top"/>, <see cref="Bottom"/>)
    /// and for what the elements around it say of it: its alignment, how far it is set in, its shading and box.
    /// </summary>
    public required ParagraphProperties Line { get; init; }

    /// <summary>The space over a line's paragraph, null for Word's automatic one (<see cref="HtmlBlock.Top"/>).</summary>
    public double? Top { get; init; }

    /// <summary>The space under a line's paragraph, null for Word's automatic one.</summary>
    public double? Bottom { get; init; }

    /// <summary>
    /// Whether a line here is loose text, in no paragraph or heading of its own, which Word sets as the
    /// document's Normal.
    /// </summary>
    public bool IsLoose { get; init; }

    /// <summary>The style the paragraphs here are of, a definition list's term or description; null for none.</summary>
    public string? StyleId { get; init; }

    /// <summary>What <c>text-align</c> the elements around say, null when none does.</summary>
    public TextAlignment? Alignment { get; init; }

    /// <summary>
    /// How a table style around the HTML aligns the document's Normal, null where none does. A table of the
    /// HTML's own is outside that style.
    /// </summary>
    public TextAlignment? StyledAlignment { get; init; }

    /// <summary>
    /// How far the elements around set in the first line of their paragraphs, null when none says. A list's items
    /// take no notice of it.
    /// </summary>
    public double? TextIndent { get; init; }

    /// <summary>How far the elements around set their blocks in from the left, in points.</summary>
    public double Indent { get; init; }

    /// <summary>How far the elements around set their blocks in from the right, in points.</summary>
    public double RightIndent { get; init; }

    /// <summary>The shading of the nearest element around that has one, which its paragraphs carry.</summary>
    public string? Shading { get; init; }

    /// <summary>The nearest element around with borders, whose paragraphs share the one box.</summary>
    public HtmlBox? Box { get; init; }

    /// <summary>What <c>line-height</c> the elements around say, null when none does.</summary>
    public HtmlLineHeight? LineHeight { get; init; }

    /// <summary>The nearest list around, null in none.</summary>
    public HtmlList? List { get; init; }

    /// <summary>
    /// The bullet the elements around have said, for the bulleted lists here that say none of their own; null when
    /// none has, or a disc, which is what a list starts from and leaves each to its level's.
    /// </summary>
    public HtmlListMarker? Bullet { get; init; }

    /// <summary>The nearest list item around, null in none.</summary>
    public HtmlListItem? Item { get; init; }

    /// <summary>Where the link around goes, null in none.</summary>
    public string? Link { get; init; }

    /// <summary>Whether white space in text stands as it is typed.</summary>
    public bool KeepsWhitespace { get; init; }

    /// <summary>Whether this is a <c>&lt;pre&gt;</c>, whose lines keep the white space at their ends too.</summary>
    public bool IsPreformatted { get; init; }
}
