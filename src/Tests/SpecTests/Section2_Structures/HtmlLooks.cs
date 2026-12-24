/// <summary>What HTML comes to in a document whose Normal is not the look of HTML's own text, as short text.</summary>
static class HtmlLooks
{
    /// <summary>
    /// A document whose Normal is 16pt red Calibri on a double line with 5pt under it, which Word was asked with.
    /// </summary>
    public static HtmlTextDefaults Document { get; } = MakeDocument();

    static HtmlTextDefaults MakeDocument()
    {
        var normal = new RunProperties
        {
            FontFamily = "Calibri",
            FontSizePoints = 16,
            ColorHex = "C00000"
        };
        var paragraph = new ParagraphProperties
        {
            LineSpacingMultiplier = 2,
            SpacingAfterPoints = 5
        };
        return new()
        {
            Text = new()
            {
                FontFamily = "Times New Roman",
                FontSizePoints = 12
            },
            Normal = normal,
            NormalParagraph = paragraph,
            Cell = normal,
            CellParagraph = paragraph
        };
    }

    /// <summary>The paragraphs of the HTML, those of its tables' cells in their place.</summary>
    public static IEnumerable<ParagraphElement> Paragraphs(string html) =>
        Paragraphs(HtmlParser.Parse(html, Document));

    static IEnumerable<ParagraphElement> Paragraphs(IEnumerable<DocumentElement> elements)
    {
        foreach (var element in elements)
        {
            switch (element)
            {
                case ParagraphElement paragraph:
                    yield return paragraph;
                    break;

                case TableElement table:
                    foreach (var paragraph in Paragraphs(table.Rows.SelectMany(_ => _.Cells).SelectMany(_ => _.Content)))
                    {
                        yield return paragraph;
                    }

                    break;
            }
        }
    }

    /// <summary>Each run as its text, face, size, colour and emphasis.</summary>
    public static string Looks(string html) =>
        string.Join(' ', Paragraphs(html).SelectMany(_ => _.Runs).Select(Look));

    static string Look(Run run)
    {
        var properties = run.Properties;
        var emphasis = string.Concat(
            properties.Bold ? "b" : "",
            properties.Italic ? "i" : "",
            properties.Underline ? "u" : "",
            properties.Strikethrough ? "s" : "");
        var face = properties.FontFamily == "Times New Roman" ? "TNR" : properties.FontFamily;
        return string.Create(
            CultureInfo.InvariantCulture,
            $"{run.Text}:{face}/{properties.FontSizePoints:0.##}/{properties.ColorHex ?? "auto"}/{emphasis}");
    }

    /// <summary>Each paragraph as its text, its indents, the space over and under it and its line.</summary>
    public static string Lines(string html) =>
        string.Join(
            ' ',
            Paragraphs(html).Select(_ =>
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"{_.Runs.Text()}:{_.Properties.LeftIndentPoints:0.##}/{_.Properties.RightIndentPoints:0.##} {_.Properties.SpacingBeforePoints:0.##}/{_.Properties.SpacingAfterPoints:0.##} x{_.Properties.LineSpacingMultiplier:0.##}")));
}
