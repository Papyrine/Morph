/// <summary>
/// What <see cref="HtmlParser"/> reads HTML as, written so a test can say it in a line.
/// </summary>
static class HtmlReading
{
    public static string Read(string html) =>
        Describe(HtmlParser.Parse(html));

    /// <summary>
    /// The elements in order. A paragraph is its runs in brackets, one after the other: bold between stars, italic
    /// between underscores, a line break as <c>/</c>, and before what it links to where it is a link. A list item
    /// opens with its marker, a <c>&gt;</c> before it for each level it is down, and another paragraph set in from
    /// the margin with how far it is. A table's rows are parted by semicolons and their cells by commas.
    /// </summary>
    public static string Describe(IEnumerable<DocumentElement> elements) =>
        string.Join(
            ' ',
            elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => Describe(paragraph),
                TableElement table => $"table({string.Join("; ", table.Rows.Select(row => string.Join(", ", row.Cells.Select(cell => Describe(cell.Content)))))})",
                HorizontalRuleElement => "rule",
                _ => _.GetType().Name
            }));

    /// <summary>Each paragraph's text with the space before and after it.</summary>
    public static string Spacing(IEnumerable<DocumentElement> elements) =>
        string.Join(
            ' ',
            elements.Select(_ => _ switch
            {
                ParagraphElement paragraph => $"{paragraph.Runs.Text()}:{paragraph.Properties.SpacingBeforePoints:0.#}/{paragraph.Properties.SpacingAfterPoints:0.#}",
                TableElement table => $"table({string.Join("; ", table.Rows.Select(row => string.Join(", ", row.Cells.Select(cell => Spacing(cell.Content)))))})",
                HorizontalRuleElement => "rule",
                _ => _.GetType().Name
            }));

    static string Describe(ParagraphElement paragraph)
    {
        var properties = paragraph.Properties;
        var lead = "";
        if (properties.Numbering is { } numbering)
        {
            lead = $"{new string('>', numbering.Level ?? 0)}{numbering.Text} ";
        }
        else if (properties.LeftIndentPoints != 0)
        {
            lead = $"{properties.LeftIndentPoints:0.#}: ";
        }

        return $"[{lead}{string.Concat(paragraph.Runs.Select(Describe))}]";
    }

    static string Describe(Run run)
    {
        var text = run.InlineImageData == null ? run.Text.Replace('\n', '/') : "picture";
        if (run.Properties.Bold)
        {
            text = $"*{text}*";
        }

        if (run.Properties.Italic)
        {
            text = $"_{text}_";
        }

        return run.HyperlinkUrl == null ? text : $"{text}@{run.HyperlinkUrl} ";
    }
}
