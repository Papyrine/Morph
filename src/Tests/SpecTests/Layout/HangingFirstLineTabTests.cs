/// <summary>
/// Where a tab sends the text after it on a hanging first line, and after a second tab. Word resolves a
/// tab on a hanging first line from where that line starts (LeftIndent − hanging), and the hanging
/// indent is an implicit Left stop there: "5.1⇥De" with left=570 hanging=570 sets "De" at the
/// LeftIndent, ahead of the paragraph's own centre stop. And a second tab straight after a first goes on
/// to the next default stop, even where the pen the first left, rounded onto the pixel grid, falls a
/// hair short of the stop it reached.
/// </summary>
public class HangingFirstLineTabTests
{
    static readonly CanonicalParagraphMeasurer measurer = LayoutTestFonts.Measurer;

    // One layout pixel: the grid a line's segments are set on
    const float pixelPoints = 0.6f;

    static readonly RunProperties font = new()
    {
        FontFamily = "Arial",
        FontSizePoints = 11
    };

    static Run Text(string text) =>
        new()
        {
            Text = text,
            Properties = font
        };

    static Run Tab() =>
        new()
        {
            Text = "\t",
            IsTab = true,
            Properties = font
        };

    // X of the run holding the text, from the start of the paragraph's first line
    static float XOf(ParagraphElement paragraph, string text) =>
        measurer.LayoutLineContents(paragraph, 451)[0].Runs.First(run => run.Text.StartsWith(text)).X;

    [Test]
    public async Task A_tab_on_a_hanging_first_line_stops_at_the_left_indent()
    {
        var paragraph = new ParagraphElement
        {
            Properties = new()
            {
                LeftIndentPoints = 28.5,
                HangingIndentPoints = 28.5,
                TabStops =
                [
                    new()
                    {
                        PositionPoints = 207.65,
                        Alignment = TabAlignment.Center
                    },
                    new()
                    {
                        PositionPoints = 415.3,
                        Alignment = TabAlignment.Right
                    }
                ]
            },
            Runs = [Text("5.1"), Tab(), Text("De vereniging zal")]
        };

        // The first line starts at the margin, so the LeftIndent is 28.5pt into it
        await Assert.That(XOf(paragraph, "De")).IsEqualTo(28.5f).Within(pixelPoints);
    }

    [Test]
    public async Task A_second_tab_goes_on_to_the_next_default_stop()
    {
        var paragraph = new ParagraphElement
        {
            Properties = new()
            {
                DefaultTabStopPoints = 39.7
            },
            Runs = [Text("Bijl:"), Tab(), Tab(), Text("Pensioenregeling")]
        };

        await Assert.That(XOf(paragraph, "Pensioenregeling")).IsEqualTo(79.4f).Within(pixelPoints);
    }
}
