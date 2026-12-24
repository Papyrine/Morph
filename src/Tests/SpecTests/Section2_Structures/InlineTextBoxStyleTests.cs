/// <summary>
/// The text of a box in a line of text is set in its own paragraphs' look: menus/03's "EVENT INTRO"/"EVENT DATE"
/// labels carry NO run rPr, and their formatting lives entirely in the Heading1 -> Normal chain (10pt, white via
/// <c>w:color w:val="FFFFFF" w:themeColor="background1"</c>). Read as WordArt they would be 36pt black, invisible
/// on the template's dark band.
/// </summary>
public class InlineTextBoxStyleTests
{
    [Test]
    public async Task UnwarpedTextBoxLabelsInheritTheirStyleColourAndSize()
    {
        var parser = new DocumentParser();
        await using var stream = File.OpenRead(ProjectFiles.ProjectDirectory + "Inputs" + "word" + "menus" + "03" + "input.docx");
        var doc = parser.Parse(stream);

        var labels = InlineBoxes(doc.Elements)
            .SelectMany(_ => _.Content)
            .OfType<ParagraphElement>()
            .SelectMany(_ => _.Runs)
            .Where(_ => _.Text.Contains("EVENT", StringComparison.OrdinalIgnoreCase))
            .ToList();

        // "EVENT INTRO" and "EVENT DATE".
        await Assert.That(labels.Count).IsEqualTo(2);
        foreach (var label in labels)
        {
            // Heading1 -> Normal resolves to white.
            await Assert.That(label.Properties.ColorHex).IsEqualTo("FFFFFF");
            // Heading1 sets w:sz 20 half-points = 10pt.
            await Assert.That(label.Properties.FontSizePoints).IsEqualTo(10d);
        }
    }

    static IEnumerable<FloatingTextBoxElement> InlineBoxes(IEnumerable<DocumentElement> elements)
    {
        foreach (var element in elements)
        {
            if (element is ParagraphElement paragraph)
            {
                foreach (var textBox in paragraph.Runs.SelectMany(_ => _.TextBoxes))
                {
                    yield return textBox;
                }
            }
            else if (element is TableElement table)
            {
                foreach (var row in table.Rows)
                {
                    foreach (var cell in row.Cells)
                    {
                        foreach (var inner in InlineBoxes(cell.Content))
                        {
                            yield return inner;
                        }
                    }
                }
            }
        }
    }
}
