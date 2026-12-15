/// <summary>
/// Centre and decimal text that would run past the right margin (or the right indent) is pulled back to end
/// there, as Word sets it. Word-probed over COM (Word 16, 2026-12-15): "Name⇥" then the text, Arial 12, on a
/// Letter page with 1in margins (a 468pt measure), one stop per paragraph. The expected starts are the x
/// Word reported for the text's first character, from the margin.
/// </summary>
public class TabPullBackTests
{
    static readonly CanonicalParagraphMeasurer mode14 = new(
        LayoutTestFonts.Resolve,
        compatibility: new()
        {
            CompatibilityMode = 14
        });

    static readonly CanonicalParagraphMeasurer mode15 = new(
        LayoutTestFonts.Resolve,
        compatibility: new()
        {
            CompatibilityMode = 15
        });

    static readonly RunProperties arial12 = new()
    {
        FontFamily = "Arial",
        FontSizePoints = 12
    };

    static ParagraphElement Paragraph(string prefix, TabAlignment alignment, double stop, string text, double rightIndent = 0) =>
        new()
        {
            Properties = new()
            {
                RightIndentPoints = rightIndent,
                TabStops =
                [
                    new()
                    {
                        PositionPoints = stop,
                        Alignment = alignment
                    }
                ]
            },
            Runs =
            [
                new()
                {
                    Text = prefix,
                    Properties = arial12
                },
                new()
                {
                    Text = "\t",
                    IsTab = true,
                    Properties = arial12
                },
                new()
                {
                    Text = text,
                    Properties = arial12
                }
            ]
        };

    static string Ms(int count) => new('M', count);

    [Test]
    // A stop inside the measure: both modes end the text at the margin, where a right stop at 468pt sets it
    [Arguments(14, 400, 20, 0, 268.2)]
    [Arguments(14, 400, 30, 0, 168.0)]
    [Arguments(15, 400, 20, 0, 268.2)]
    [Arguments(15, 400, 30, 0, 168.0)]
    // ...and at the right indent's edge (432pt) when the stop is inside that
    [Arguments(14, 380, 20, 36, 232.2)]
    [Arguments(15, 380, 20, 36, 232.2)]
    // A stop past the indent: mode 14 centres on it and runs over, mode 15 ends at the margin
    [Arguments(14, 440, 10, 36, 390.0)]
    [Arguments(15, 440, 10, 36, 367.8)]
    [Arguments(14, 500, 10, 0, 450.0)]
    [Arguments(15, 500, 10, 0, 367.8)]
    // A text that fits is centred on its stop
    [Arguments(14, 400, 10, 0, 349.8)]
    [Arguments(15, 400, 10, 0, 349.8)]
    public async Task CentredText_IsPulledBack_ToEndAtTheMargin(int mode, double stop, int count, double rightIndent, double wordStart)
    {
        var measurer = mode == 14 ? mode14 : mode15;
        var lines = measurer.LayoutLineContents(Paragraph("Name", TabAlignment.Center, stop, Ms(count), rightIndent), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        var text = lines[0].Runs.Single(_ => _.Text.StartsWith('M'));
        await Assert.That(Math.Abs(text.X - wordStart)).IsLessThanOrEqualTo(1.0);
    }

    [Test]
    [Arguments(14, 400, 10, 358.2)]
    [Arguments(14, 400, 16, 298.2)]
    [Arguments(15, 400, 10, 358.2)]
    [Arguments(15, 400, 16, 298.2)]
    // Past the margin: mode 14 puts the point on the stop, mode 15 ends the text at the margin
    [Arguments(14, 500, 10, 493.2)]
    [Arguments(15, 500, 10, 358.2)]
    public async Task DecimalText_IsPulledBack_ToEndAtTheMargin(int mode, double stop, int count, double wordStart)
    {
        var measurer = mode == 14 ? mode14 : mode15;
        var lines = measurer.LayoutLineContents(Paragraph("Name", TabAlignment.Decimal, stop, "1." + Ms(count)), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        var text = lines[0].Runs.Single(_ => _.Text.StartsWith('1'));
        await Assert.That(Math.Abs(text.X - wordStart)).IsLessThanOrEqualTo(1.0);
    }
}
