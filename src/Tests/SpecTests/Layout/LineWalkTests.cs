/// <summary>
/// A paragraph set a line at a time (<see cref="CanonicalParagraphMeasurer.NextLine"/>) comes out as it does
/// set whole, at the measure every line has when no float is in the way: what stands above a float, and below
/// one, is then what it would be on a page without it.
/// </summary>
public class LineWalkTests
{
    static async Task ComesOutAlike(ParagraphElement paragraph, float width, CanonicalParagraphMeasurer measurer)
    {
        var whole = measurer.LayoutLineContents(paragraph, width);
        var walked = new List<LaidOutLine>();
        var place = measurer.FirstPlace(paragraph, width);
        while (place is {Ended: false})
        {
            var (line, next) = measurer.NextLine(paragraph, width, default, place, new(walked.Count, null, false));
            if (line is { } set)
            {
                walked.Add(set);
            }

            place = next;
        }

        await Assert.That(string.Join('\n', walked.Select(Describe))).IsEqualTo(string.Join('\n', whole.Select(Describe)));
    }

    static string Describe(LaidOutLine line) =>
        $"{line.Width} {line.Height} {line.Ascent} {line.Overhang} {line.DrawPad} {line.Images.Count} " +
        string.Join('|', line.Runs.Select(_ => $"{_.X} {_.Width} {_.Text}")) +
        string.Join(',', line.FootnoteReferenceIds ?? []) + string.Join(',', line.EndnoteReferenceIds ?? []);

    [Test]
    [Arguments("agendas-minutes/14")]
    [Arguments("business-plans/06")]
    [Arguments("table_of_contents/03")]
    [Arguments("decimal_tabs/01")]
    [Arguments("hyphenation_auto")]
    [Arguments("align_mixed")]
    [Arguments("resumes/18")]
    [Arguments("text_wrapping_break")]
    public async Task Every_paragraph_of_a_document_comes_out_alike(string scenario)
    {
        var input = Path.Combine(ScenarioInputs.Root(ScenarioFormat.Word), scenario, "input.docx");
        var document = new DocumentParser().Parse(input);
        var measurer = LayoutTestFonts.Measurer;
        foreach (var paragraph in document.Elements.Paragraphs())
        {
            await ComesOutAlike(paragraph, 300, measurer);
            await ComesOutAlike(paragraph, 90, measurer);
        }
    }

    [Test]
    // A line is given its words a few at a time, and one with more of them than that has to ask again: 400
    // one-letter words in one line, and a line that ends in 500 spaces
    public async Task A_line_of_many_words_comes_out_alike()
    {
        var letters = string.Join(' ', Enumerable.Repeat("i", 400));
        await ComesOutAlike(Paragraph(letters), 1800, LayoutTestFonts.Measurer);
        await ComesOutAlike(Paragraph("one two" + new string(' ', 500) + "three four"), 60, LayoutTestFonts.Measurer);
        await ComesOutAlike(Paragraph(new string('W', 300)), 100, LayoutTestFonts.Measurer);
        await ComesOutAlike(Paragraph(""), 100, LayoutTestFonts.Measurer);
    }

    [Test]
    public async Task Hyphenated_words_come_out_alike()
    {
        var text = string.Join(' ', Enumerable.Repeat("internationalization representative characteristically", 40));
        var paragraph = new ParagraphElement
        {
            Runs = [new() {Text = text, Properties = new() {FontFamily = "Arial", FontSizePoints = 10}}],
            Properties = new()
            {
                AutoHyphenation = new() {AutoHyphenation = true}
            }
        };

        await ComesOutAlike(paragraph, 100, LayoutTestFonts.Measurer);
        await Assert.That(LayoutTestFonts.Measurer.LayoutLineContents(paragraph, 100).Any(_ => _.Runs[^1].Text.EndsWith('-'))).IsTrue();
    }

    static ParagraphElement Paragraph(string text) =>
        new()
        {
            Runs = text.Length == 0 ? [] : [new() {Text = text, Properties = new() {FontFamily = "Arial", FontSizePoints = 10}}],
            Properties = new()
        };
}
