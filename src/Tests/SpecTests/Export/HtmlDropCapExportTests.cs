/// <summary>
/// A drop cap (<c>w:framePr/@w:dropCap</c>) is a paragraph of its own that the next one wraps around,
/// so it is written floated left; hung in the margin, it stands its measured width left of the text.
/// </summary>
public class HtmlDropCapExportTests
{
    static string Html(DropCapPosition position)
    {
        var cap = new ParagraphElement
        {
            Runs =
            [
                new()
                {
                    Text = "W",
                    Properties = new()
                    {
                        FontFamily = "Arial",
                        FontSizePoints = 33
                    }
                }
            ],
            Properties = new()
            {
                DropCap = position,
                DropCapLines = 3
            }
        };
        return HtmlExporter.Export(
            Doc(cap, Para(TextRun("ord wrapped around the capital."))),
            new()
            {
                EmitDocument = false,
                FontDirectory = (ProjectFiles.ProjectDirectory + ".." + "Fonts").FullPath
            });
    }

    [Test]
    public async Task ADroppedCapital_Floats()
    {
        var html = Html(DropCapPosition.Drop);

        await Assert.That(html).Contains("float: left; margin: 0 0.1em 0 0");
    }

    [Test]
    public async Task ACapitalInTheMargin_HangsByItsWidth()
    {
        var html = Html(DropCapPosition.Margin);

        // Arial's W, measured at 33pt.
        await Assert.That(html).Contains("float: left");
        await Assert.That(html).Contains("margin: 0 0 0 -31.2pt");
    }
}
