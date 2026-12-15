/// <summary>
/// What Word does with the text of a right, centre or decimal tab that does not fit, by compatibility mode.
/// Word-probed by rendering (Word 16, 2026-12-15, the positions read off the XPS it exports): "NameName…"
/// (eight, 256pt) then a tab and 300pt of "M", Arial 12 on a 468pt measure. Word draws on a grid that set the
/// 30 "M"s 306pt wide; the expected starts here are where the same alignment puts Morph's 300pt, so a start
/// Word drew at 162.1 to end at the margin is expected at 168.
/// </summary>
public class TabRunOverTests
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

    static Run Text(string text) =>
        new()
        {
            Text = text,
            Properties = arial12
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
                Text(prefix),
                new()
                {
                    Text = "\t",
                    IsTab = true,
                    Properties = arial12
                },
                Text(text)
            ]
        };

    static readonly string names = string.Concat(Enumerable.Repeat("Name", 8));

    static readonly string thirtyMs = new('M', 30);

    static double TextStart(LaidOutLine line) =>
        line.Runs.First(_ => _.Text.Length > 0 && _.Text[0] is 'M' or '1').X;

    // Mode 14: a stop at or past the right indent sets its text as the stop says and keeps the line whole.
    // A right stop's text that cannot end at the stop starts at the pen (Word 256.4), past the margin.
    [Test]
    [Arguments(468, 0)]
    [Arguments(500, 0)]
    [Arguments(468, 36)]
    [Arguments(440, 36)]
    [Arguments(432, 36)]
    public async Task Mode14_RightStopAtTheIndent_SetsTheTextAtThePen(double stop, double rightIndent)
    {
        var lines = mode14.LayoutLineContents(Paragraph(names, TabAlignment.Right, stop, thirtyMs, rightIndent), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        await Assert.That(Math.Abs(TextStart(lines[0]) - 256)).IsLessThanOrEqualTo(1.0);
    }

    // ...words and all: six spaced "MMMMM" stay on the line, and so do twelve after a short "Name".
    [Test]
    [Arguments("NameNameNameNameNameNameNameName", 6, 256.0)]
    [Arguments("Name", 12, 32.0)]
    public async Task Mode14_RightStopAtTheIndent_NeverWrapsItsWords(string prefix, int words, double textStart)
    {
        var text = string.Join(' ', Enumerable.Repeat("MMMMM", words));
        var lines = mode14.LayoutLineContents(Paragraph(prefix, TabAlignment.Right, 468, text), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        await Assert.That(Math.Abs(TextStart(lines[0]) - textStart)).IsLessThanOrEqualTo(1.0);
    }

    // A centre stop at the margin centres the text on it (Word from 315.3, its 306pt) and a decimal one
    // stands the point on it (Word's "1" at 461.8), both running past the margin on the one line.
    [Test]
    [Arguments(false, 318.0)]
    [Arguments(true, 461.3)]
    public async Task Mode14_CentreAndDecimalStopsAtTheMargin_RunOver(bool isDecimal, double textStart)
    {
        var lines = mode14.LayoutLineContents(
            Paragraph(names, isDecimal ? TabAlignment.Decimal : TabAlignment.Center, 468, (isDecimal ? "1." : "") + thirtyMs),
            468);

        await Assert.That(lines.Count).IsEqualTo(1);
        await Assert.That(Math.Abs(TextStart(lines[0]) - textStart)).IsLessThanOrEqualTo(1.0);
    }

    // A right stop inside the margin, by as little as a point, wraps in mode 14 as it does in mode 15, and so
    // does every one of these stops in mode 15: the tab goes to the next line, where the text ends at the stop
    // (Word drew it from 161.0 at 467pt, 154.3 at 460pt) or, for a stop past the margin, at the margin.
    [Test]
    [Arguments(14, "right", 467, 167.0)]
    [Arguments(14, "right", 460, 160.0)]
    [Arguments(14, "center", 400, 168.0)]
    [Arguments(15, "right", 468, 168.0)]
    [Arguments(15, "right", 500, 168.0)]
    [Arguments(15, "center", 468, 168.0)]
    [Arguments(15, "right", 400, 100.0)]
    public async Task StopsThatDoNotRunOver_WrapTheTab(int mode, string alignment, double stop, double textStart)
    {
        var lines = (mode == 14 ? mode14 : mode15).LayoutLineContents(Paragraph(names, alignment == "right" ? TabAlignment.Right : TabAlignment.Center, stop, thirtyMs), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(Math.Abs(TextStart(lines[1]) - textStart)).IsLessThanOrEqualTo(1.0);
    }

    [Test]
    public async Task Mode15_DecimalStopAtTheMargin_WrapsTheTab()
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, TabAlignment.Decimal, 468, "1." + thirtyMs), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(Math.Abs(TextStart(lines[1]) - 158.0)).IsLessThanOrEqualTo(1.0);
    }
}
