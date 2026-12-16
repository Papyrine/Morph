/// <summary>
/// What Word does with a tab to a stop at or past a paragraph's right indent, by compatibility mode, and
/// with a tab whose text does not fit the line it opens. Word-probed by rendering (Word 16, 2026-12-16, the
/// positions read off the XPS it exports): "NameName…" (eight, 256pt) then a tab and "M"s (each 10pt),
/// Arial 12 on a 468pt measure, under a 36pt right indent unless a case says otherwise, so the indent
/// stands at 432pt and the margin at 468pt. Word draws on a grid that set the "M"s 10.2pt wide; the
/// expected starts here are where the same alignment puts Morph's 10pt "M"s.
/// </summary>
public class TabPastIndentTests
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

    static ParagraphElement Paragraph(string prefix, TabAlignment alignment, double stop, string text, double rightIndent = 36) =>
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

    static string Ms(int count) => new('M', count);

    static string Words(int count) => string.Join(' ', Enumerable.Repeat("MMMMM", count));

    static TabAlignment Alignment(string alignment) =>
        alignment switch
        {
            "right" => TabAlignment.Right,
            "center" => TabAlignment.Center,
            "decimal" => TabAlignment.Decimal,
            _ => TabAlignment.Left
        };

    // The text after the tab on each line, and where it starts.
    static string LineText(LaidOutLine line) =>
        string.Concat(line.Runs.Select(_ => _.Text)).Replace(names, "");

    static double TextStart(LaidOutLine line) =>
        line.Runs.First(_ => _.Text.Length > 0 && _.Text[0] is 'M' or '1').X;

    // Mode 15: a stop between the indent and the margin keeps the tab on the line, sets text that cannot end
    // at the stop at the pen, and breaks it at the margin, 21 "M"s on the line (20 after "1."), and the rest
    // on the next.
    [Test]
    [Arguments("right", 432, "", 21)]
    [Arguments("right", 440, "", 21)]
    [Arguments("right", 468, "", 21)]
    [Arguments("center", 432, "", 21)]
    [Arguments("center", 468, "", 21)]
    [Arguments("decimal", 432, "1.", 20)]
    public async Task Mode15_StopPastTheIndent_BreaksItsTextAtTheMargin(string alignment, double stop, string number, int onTheLine)
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, Alignment(alignment), stop, number + Ms(30)), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(Math.Abs(TextStart(lines[0]) - 256)).IsLessThanOrEqualTo(2.0);
        await Assert.That(LineText(lines[0])).IsEqualTo(number + Ms(onTheLine));
        await Assert.That(LineText(lines[1])).IsEqualTo(Ms(30 - onTheLine));
    }

    // ...as words wrap there: four of six spaced "MMMMM" (Word to 466.4), and eight of twelve after "Name".
    [Test]
    [Arguments("right", 8, 6, 4)]
    [Arguments("center", 8, 6, 4)]
    [Arguments("right", 1, 12, 8)]
    public async Task Mode15_StopPastTheIndent_WrapsItsWordsAtTheMargin(string alignment, int nameCount, int words, int onTheLine)
    {
        var prefix = string.Concat(Enumerable.Repeat("Name", nameCount));
        var lines = mode15.LayoutLineContents(Paragraph(prefix, Alignment(alignment), 432, Words(words)), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(LineText(lines[0]).Replace(prefix, "").Trim()).IsEqualTo(Words(onTheLine));
        await Assert.That(LineText(lines[1]).Trim()).IsEqualTo(Words(words - onTheLine));
    }

    // Text that fits there is set as the stop says: 180pt from a right stop at 432 runs from the pen to 436
    // on the one line; 100pt ends at a right stop at 432 or 440; a centre or decimal stop at 432 or 440 ends
    // text that would run past the margin at the margin, not the indent (Word 288.1, 278.1 and 366.2).
    [Test]
    [Arguments("right", 432, "", 18, 256.0)]
    [Arguments("right", 432, "", 10, 332.0)]
    [Arguments("right", 440, "", 10, 340.0)]
    [Arguments("center", 432, "", 18, 288.0)]
    [Arguments("decimal", 432, "1.", 18, 278.0)]
    [Arguments("center", 440, "", 10, 368.0)]
    public async Task Mode15_StopPastTheIndent_SetsTextThatFitsTheMargin(string alignment, double stop, string number, int count, double textStart)
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, Alignment(alignment), stop, number + Ms(count)), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        await Assert.That(Math.Abs(TextStart(lines[0]) - textStart)).IsLessThanOrEqualTo(1.0);
    }

    // A left stop there sets the text at the stop and breaks it at the margin: three "M"s from 432, two from
    // 440.
    [Test]
    [Arguments(432, 3)]
    [Arguments(440, 2)]
    public async Task Mode15_LeftStopPastTheIndent_BreaksItsTextAtTheMargin(double stop, int onTheLine)
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, TabAlignment.Left, stop, Ms(30)), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(Math.Abs(TextStart(lines[0]) - stop)).IsLessThanOrEqualTo(1.0);
        await Assert.That(LineText(lines[0])).IsEqualTo(Ms(onTheLine));
        await Assert.That(LineText(lines[1])).IsEqualTo(Ms(30 - onTheLine));
    }

    // A right, centre or decimal stop past the margin is clamped to the indent: 100pt ends at 432 (Word drew
    // the right one from 330.4, the decimal one's "1" from 320.2).
    [Test]
    [Arguments("right", 480, "", 332.0)]
    [Arguments("right", 500, "", 332.0)]
    [Arguments("center", 500, "", 332.0)]
    [Arguments("decimal", 500, "1.", 322.0)]
    public async Task Mode15_StopPastTheMargin_IsClampedToTheIndent(string alignment, double stop, string number, double textStart)
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, Alignment(alignment), stop, number + Ms(10)), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        await Assert.That(Math.Abs(TextStart(lines[0]) - textStart)).IsLessThanOrEqualTo(1.0);
    }

    // A stop past the margin, and one inside the indent, wrap the tab as a stop does without an indent: the
    // text ends on the next line at the indent (Word from 126.1) or at the stop (Word 114.1 and 236.6).
    [Test]
    [Arguments(500, 30, 132.0)]
    [Arguments(420, 30, 120.0)]
    [Arguments(420, 18, 240.0)]
    public async Task Mode15_StopsThatDoNotReachTheMargin_WrapTheTab(double stop, int count, double textStart)
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, TabAlignment.Right, stop, Ms(count)), 468);

        await Assert.That(lines.Count).IsEqualTo(2);
        await Assert.That(Math.Abs(TextStart(lines[1]) - textStart)).IsLessThanOrEqualTo(1.0);
    }

    // Mode 14: a left stop at or past the indent sets the text at the stop and runs it over on the one line, as
    // a right, centre or decimal one does (TabRunOverTests).
    [Test]
    [Arguments(432, 36)]
    [Arguments(440, 36)]
    [Arguments(480, 36)]
    [Arguments(468, 0)]
    public async Task Mode14_LeftStopAtTheIndent_RunsOver(double stop, double rightIndent)
    {
        var lines = mode14.LayoutLineContents(Paragraph(names, TabAlignment.Left, stop, Ms(30), rightIndent), 468);

        await Assert.That(lines.Count).IsEqualTo(1);
        await Assert.That(Math.Abs(TextStart(lines[0]) - stop)).IsLessThanOrEqualTo(1.0);
        await Assert.That(LineText(lines[0])).IsEqualTo(Ms(30));
    }

    // A tab whose text does not fit wraps, and on the line it opens has nowhere further to go: its text is
    // broken where that line ends, although it would fit a line of its own. Both modes, from a left stop at
    // 420 under the indent or 440 without one: one "M" or two after the tab, the rest on the line after.
    [Test]
    [Arguments(14, 420, 36, 1)]
    [Arguments(15, 420, 36, 1)]
    [Arguments(14, 440, 0, 2)]
    [Arguments(15, 440, 0, 2)]
    public async Task TabThatOpensALine_BreaksItsTextWhereTheLineEnds(int mode, double stop, double rightIndent, int onTheLine)
    {
        var lines = (mode == 14 ? mode14 : mode15).LayoutLineContents(Paragraph(names, TabAlignment.Left, stop, Ms(30), rightIndent), 468);

        await Assert.That(lines.Count).IsEqualTo(3);
        await Assert.That(LineText(lines[0])).IsEqualTo("");
        await Assert.That(Math.Abs(TextStart(lines[1]) - stop)).IsLessThanOrEqualTo(1.0);
        await Assert.That(LineText(lines[1])).IsEqualTo(Ms(onTheLine));
        await Assert.That(LineText(lines[2])).IsEqualTo(Ms(30 - onTheLine));
    }

    // ...and where none of it fits, the tab takes a line of its own: mode 15, a left stop at the margin
    // without an indent, or past it with one.
    [Test]
    [Arguments(468, 0, 30)]
    [Arguments(480, 36, 10)]
    public async Task TabThatOpensALine_WithNoRoom_TakesALineOfItsOwn(double stop, double rightIndent, int count)
    {
        var lines = mode15.LayoutLineContents(Paragraph(names, TabAlignment.Left, stop, Ms(count), rightIndent), 468);

        await Assert.That(lines.Count).IsEqualTo(3);
        await Assert.That(LineText(lines[1])).IsEqualTo("");
        await Assert.That(LineText(lines[2])).IsEqualTo(Ms(count));
    }
}
