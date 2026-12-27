/// <summary>
/// Numbering/bullet information for a paragraph.
/// </summary>
sealed record NumberingInfo
{
    /// <summary>
    /// The text to display before the paragraph content (e.g., "•", "1.", "A)").
    /// </summary>
    public required string Text { get; init; }

    /// <summary>
    /// Whether the level's marker is hidden text (<c>w:lvl/w:rPr/w:vanish</c>): <see cref="Text"/> is empty
    /// then, and the paragraph's text stands past the tab all the same.
    /// </summary>
    public bool IsHidden { get; init; }

    /// <summary>
    /// Whether the first line's text follows a marker, seen or hidden. A level with no text of its own has
    /// none, and its paragraph starts where any other does.
    /// </summary>
    public bool TakesRoom => Text.Length > 0 || IsHidden;

    /// <summary>
    /// The paragraph's own counter in its level's <c>w:numFmt</c>, without the level text round it
    /// ("3" where <see cref="Text"/> is "3."). It is what a page number carries as its chapter
    /// (<see cref="PageSettings.ChapterStyle"/>). Null for a bullet.
    /// </summary>
    public string? LevelNumber { get; init; }

    /// <summary>
    /// The paragraph's number in its list, whatever it is written as: 28 where <see cref="Text"/> is "bb.".
    /// The exporters start a list at it, and tell by it where one list ends and the next begins. Null for a
    /// bullet.
    /// </summary>
    public int? Number { get; init; }

    /// <summary>
    /// Zero-based multilevel-list level (<c>w:ilvl</c>). Null when the source carries no level
    /// concept (e.g. a synthetic document). The exporters use this to reconstruct list nesting;
    /// visual indentation is resolved separately into <see cref="ParagraphProperties.LeftIndentPoints"/>.
    /// </summary>
    public int? Level { get; init; }

    /// <summary>
    /// Font family for the numbering text. Null means use paragraph font.
    /// </summary>
    public string? FontFamily { get; init; }

    /// <summary>
    /// Whether the marker is drawn in <see cref="FontFamily"/> rather than the text's face: a slide
    /// bullet's a:buFont names the face PowerPoint draws it in (color-block's Arial dot is half the
    /// size of its body face's). A symbol font's marker is never drawn in it, which no face here is.
    /// </summary>
    public bool DrawsInOwnFont { get; init; }

    /// <summary>
    /// The label's own size, from the numbering level's <c>w:lvl/w:rPr/w:sz</c>. Null = the level
    /// declares none and the label is set at the size of the paragraph's text.
    /// </summary>
    public double? FontSizePoints { get; init; }

    /// <summary>
    /// Marker colour from the numbering level's own <c>w:lvl/w:rPr/w:color</c> (hex, no #).
    /// Null = no level colour; the marker takes the paragraph's first-run colour instead
    /// (business-plans/12's SWOT bullets declare lavender/grey at the level).
    /// </summary>
    public string? ColorHex { get; init; }

    /// <summary>
    /// All that a Word list's marker is drawn in: its paragraph mark's look with what the level states
    /// (<c>w:lvl/w:rPr</c>) over it (<c>DocumentParser.MarkerLook</c>). Null on a slide and in HTML, where the
    /// marker takes after its paragraph's first run, with <see cref="FontSizePoints"/> and
    /// <see cref="ColorHex"/> over it.
    /// </summary>
    public RunProperties? Look { get; init; }

    /// <summary>
    /// The indent position for the number/bullet in points (from left margin).
    /// </summary>
    public double IndentPoints { get; init; }

    /// <summary>
    /// The hanging indent (space between number and text) in points.
    /// </summary>
    public double HangingIndentPoints { get; init; }

    /// <summary>
    /// <c>w:lvlJc="right"</c>: the marker right-aligns — its RIGHT edge sits at the number
    /// position (left − hanging), the numeral growing leftward into the margin so the periods of
    /// I./VIII./XVIII. line up. Probed at 24pt (<c>_probe_numtab</c>): right edges landed within
    /// 3px of the position at two geometries while left-jc markers start there instead.
    /// </summary>
    public bool MarkerRightAligned { get; init; }

    /// <summary>What follows the marker (<c>w:lvl/w:suff</c>); a tab when the level declares none.</summary>
    public ListMarkerSuffix Suffix { get; init; }

    /// <summary>
    /// The level's counter style (<c>w:numFmt</c>). Drives the ordered-list marker style in the
    /// HTML export so roman/letter lists don't collapse to decimal; <see cref="ListNumberFormat.Decimal"/>
    /// is the browser default and stays clean.
    /// </summary>
    public ListNumberFormat Format { get; init; } = ListNumberFormat.Decimal;
}
