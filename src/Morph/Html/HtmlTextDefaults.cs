/// <summary>
/// What HTML text is set in where nothing in the markup says otherwise. Word sets a paragraph and a heading
/// in the browser's default serif, but text that is in neither, a list item and a table cell in the Normal
/// style of the document the HTML goes into: its font, size and colour, and but for the text beside a list
/// item's marker its line and paragraph spacing too.
/// </summary>
sealed record HtmlTextDefaults
{
    /// <summary>
    /// The size HTML text is set at when nothing sizes it: CSS's <c>medium</c>, 16px, which is 12pt.
    /// Word imports at it too — XPS-read 2026-10-11 off html_complex's own AltChunk
    /// (<c>_probe_htmlsize</c>): paragraphs draw at an em of 12.00, headings at 24.02 and 18.02,
    /// superscripts at 7.80, and table cells and list items at 12.00 as well, the Normal of a document
    /// that declares no styles. The model's own default of 11pt sets every HTML line 8% narrow.
    /// </summary>
    public const double FontSizePoints = 12;

    public required RunProperties Text { get; init; }

    /// <summary>The look of loose text and of a list item: Normal where the HTML stands.</summary>
    public required RunProperties Normal { get; init; }

    /// <summary>The paragraph a line of loose text makes.</summary>
    public ParagraphProperties NormalParagraph { get; init; } = Normal240;

    /// <summary>
    /// The look of a table cell's text. A table of the HTML's own stands outside the style of a table the HTML
    /// is in, which <see cref="Normal"/> takes the weight and colour of.
    /// </summary>
    public required RunProperties Cell { get; init; }

    /// <summary>A cell's own paragraph.</summary>
    public ParagraphProperties CellParagraph { get; init; } = Normal240;

    // Word's Normal, unless the document has another: a 278/240 line with 8pt after it.
    static ParagraphProperties Normal240 { get; } = new()
    {
        LineSpacingMultiplier = 278.0 / 240,
        SpacingAfterPoints = 8
    };

    /// <summary>
    /// The defaults of HTML that goes into no document, so that all of it is set in the one face.
    /// </summary>
    public static HtmlTextDefaults Of(string fontFamily)
    {
        var properties = new RunProperties
        {
            FontFamily = fontFamily,
            FontSizePoints = FontSizePoints
        };
        return new()
        {
            Text = properties,
            Normal = properties,
            Cell = properties
        };
    }
}
